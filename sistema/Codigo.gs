/**
 * ============================================================
 *  SISTEMA DE APROVAÇÃO DE CONTEÚDO — ARQUIVO ÚNICO
 *  Cole este arquivo inteiro no Código.gs do Apps Script.
 *  Não precisa de nenhum outro arquivo (só o appsscript.json).
 * ============================================================
 */

/**
 * ============================================================
 *  SISTEMA DE APROVAÇÃO DE CONTEÚDO
 *  Arquivo: Codigo.gs
 *  Menu da planilha, abas, geração de links, validação,
 *  mensagens para o cliente e automações (gatilhos).
 * ============================================================
 */

// Nomes das abas
const VERSAO_SISTEMA = '102'; // preenchida ao montar o arquivo único
const ABA_PROJETOS = 'Projetos';
const ABA_RESPOSTAS = 'Respostas';
const ABA_COMO_USAR = 'Como usar';
const ABA_VER = 'Ver respostas';
const ABA_ARQ_PROJ = 'Arquivo – Projetos';
const ABA_ARQ_RESP = 'Arquivo – Respostas';
const ABA_EQUIPE = 'Equipe';
const ABA_ESTADO = '_Estado'; // aba oculta: guarda a última avaliação de cada tela

// Colunas da aba "Projetos" (o script procura pelo NOME do cabeçalho,
// então dá para mudar a ordem das colunas sem quebrar nada)
const COLUNAS_PROJETOS = [
  'Cliente', 'Ação', 'Revista', 'Perfil Instagram', 'Collab', 'Responsável', 'E-mail do responsável',
  'Veiculação', 'Prazo de aprovação', 'Link da pasta', 'Link de aprovação', 'Link curto', 'Status',
  'Última resposta', 'Ativo', 'Token'
];

const COLUNAS_RESPOSTAS = [
  'Data/hora', 'Cliente', 'Ação', 'Respondido por', 'Peça',
  'Tela/card', 'Decisão', 'Trecho comentado', 'Comentário', 'Fotos enviadas', 'Arquivo modificado em', 'Chave', 'Token'
];

// Textos de status (o emoji ajuda a bater o olho; as cores vêm da formatação condicional)
const STATUS = {
  AGUARDANDO: '⏳ Aguardando',
  VISUALIZADO: '👀 Visualizado',
  APROVADO: '✅ Aprovado',
  AJUSTES: '✏️ Ajustes pedidos',
  PARCIAL: '◐ Respondido em parte',
  ALTERADO: '⚠️ Alterado após aprovação',
  ENCERRADO: '⛔ Encerrado',
  ERRO: '❌ Erro na pasta',
};

// Cores por status: [fundo, texto]
const CORES_STATUS = {
  ALTERADO: ['#FDE7C2', '#7A4100'],
  AJUSTES: ['#FCE8D8', '#8A3A00'],
  APROVADO: ['#DDF3E4', '#0F5132'],
  PARCIAL: ['#E8F0FB', '#1C3D73'],
  VISUALIZADO: ['#EDE7F6', '#40236E'],
  AGUARDANDO: ['#F1F1F1', '#444444'],
  ENCERRADO: ['#E0E0E0', '#777777'],
  ERRO: ['#F9D6D5', '#8C1D18'],
};

/** Texto do status sem o emoji (usado para comparar). */
function textoStatus_(chave) {
  return STATUS[chave].replace(/^\S+\s/, '');
}

/** Diz se o valor da célula de status corresponde a um status. */
function statusEh_(valor, chave) {
  return String(valor || '').indexOf(textoStatus_(chave)) >= 0;
}

// ------------------------------------------------------------
//  MENU
// ------------------------------------------------------------

function onOpen() {
  const ui = SpreadsheetApp.getUi();
  ui.createMenu('Aprovações')
    .addItem('Gerar link desta linha', 'menuGerarLink')
    .addItem('Validar pasta', 'menuValidarPasta')
    .addItem('Abrir prévia', 'menuAbrirPrevia')
    .addItem('Copiar mensagem para o cliente', 'menuCopiarMensagem')
    .addSeparator()
    .addItem('Verificar alterações no Drive agora', 'menuVerificarAlteracoes')
    .addItem('Ver respostas desta linha', 'menuVerRespostas')
    .addItem('Mostrar todas as respostas', 'menuMostrarTodas')
    .addItem('Arquivar projetos encerrados', 'menuArquivar')
    .addSeparator()
    .addItem('Limpar respostas desta linha (para testar de novo)', 'menuLimparRespostas')
    .addSeparator()
    .addItem('Atualizar sistema', 'menuAtualizarSistema')
    .addItem('Desfazer última atualização', 'menuDesfazerAtualizacao')
    .addSeparator()
    .addSubMenu(ui.createMenu('Configuração')
      .addItem('1. Preparar planilha', 'prepararPlanilha')
      .addItem('2. Informar endereço do Web App', 'configurarUrlWebApp')
      .addItem('3. Ativar automações', 'ativarAutomacoes')
      .addItem('Texto do topo da página', 'configurarTextoTopo')
      .addItem('Página externa (GitHub)', 'configurarPaginaExterna')
      .addSeparator()
      .addItem('Criar pasta de exemplo', 'criarPastaDeExemplo'))
    .addToUi();
}

// ------------------------------------------------------------
//  ATUALIZAR SISTEMA (baixa a versão nova do GitHub e se instala)
//  Precisa, uma vez só: a chave "API do Google Apps Script" ligada em
//  script.google.com/home/usersettings e o appsscript.json com os oauthScopes do sistema.
// ------------------------------------------------------------

const FONTE_SISTEMA = 'https://raw.githubusercontent.com/egcnprojetosespeciais/aprovacoes/main/sistema/';

function apiScript_(metodo, caminho, corpo) {
  const r = UrlFetchApp.fetch('https://script.googleapis.com/v1/projects/' + ScriptApp.getScriptId() + caminho, {
    method: metodo,
    contentType: 'application/json',
    payload: corpo ? JSON.stringify(corpo) : undefined,
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
    muteHttpExceptions: true,
  });
  const txt = r.getContentText();
  if (r.getResponseCode() >= 300) {
    if (/has not been used|is disabled|SERVICE_DISABLED|User has not enabled the Apps Script API/i.test(txt)) {
      throw new Error('A chave "API do Google Apps Script" está desligada.\n\nAbra script.google.com/home/usersettings, ligue a chave e tente de novo (pode levar alguns minutos para valer).');
    }
    if (r.getResponseCode() === 403 && /scope|insufficient/i.test(txt)) {
      throw new Error('Falta a permissão para o sistema se atualizar. Confira o arquivo appsscript.json (passo único da configuração do atualizador).\n\nResposta do Google: ' + txt.slice(0, 400));
    }
    throw new Error('O Google recusou a atualização (' + r.getResponseCode() + '): ' + txt.slice(0, 300));
  }
  return txt ? JSON.parse(txt) : {};
}

function baixarDoGitHub_(arquivo) {
  const r = UrlFetchApp.fetch(FONTE_SISTEMA + arquivo + '?t=' + Date.now(), { muteHttpExceptions: true, headers: { 'Cache-Control': 'no-cache' } });
  if (r.getResponseCode() !== 200) throw new Error('Não consegui baixar a versão nova do GitHub (' + r.getResponseCode() + '). Tente de novo em alguns minutos.');
  return r.getContentText('UTF-8');
}

/** Identificador da implantação (o pedaço AKfycb… do endereço do Web App). */
function idImplantacao_() {
  const m = urlWebApp_().match(/\/macros\/s\/([^/]+)\/exec/);
  if (!m) throw new Error('Não encontrei o endereço do Web App. Use Aprovações → Configuração → Informar endereço do Web App.');
  return m[1];
}

/** Grava o código no projeto, cria uma versão e coloca essa versão no ar (mesmo endereço, os links continuam). */
function instalarCodigo_(codigo, descricao) {
  const conteudo = apiScript_('get', '/content');
  const arquivos = conteudo.files || [];
  const alvo = arquivos.find((f) => f.type === 'SERVER_JS' && /const VERSAO_SISTEMA\s*=/.test(f.source || ''));
  if (!alvo) throw new Error('Não encontrei o arquivo do sistema no projeto.');
  alvo.source = codigo;
  apiScript_('put', '/content', { files: arquivos });
  const versao = apiScript_('post', '/versions', { description: descricao });
  const id = idImplantacao_();
  const atual = apiScript_('get', '/deployments/' + id);
  const cfg = atual.deploymentConfig || {};
  apiScript_('put', '/deployments/' + id, {
    deploymentConfig: {
      scriptId: ScriptApp.getScriptId(),
      versionNumber: versao.versionNumber,
      manifestFileName: cfg.manifestFileName || 'appsscript',
      description: descricao,
    },
  });
  return { anterior: cfg.versionNumber || null, nova: versao.versionNumber };
}

/**
 * Baixa e instala a versão do GitHub, se for mais nova. Devolve { nova, notas } ou null se já está em dia.
 * Não usa janelas: serve para o menu e para a verificação automática de hora em hora.
 */
function atualizarDoGitHub_(confirmar) {
  const info = JSON.parse(baixarDoGitHub_('versao.json'));
  const nova = String(info.versao || '');
  if (!(Number(nova) > Number(VERSAO_SISTEMA))) return null;
  if (confirmar && !confirmar(nova, info.notas || '')) return null;
  const codigo = baixarDoGitHub_('Codigo.gs');
  const m = codigo.match(/const VERSAO_SISTEMA = '(\d+)'/);
  if (!m || m[1] !== nova || codigo.length < 100000 || codigo.indexOf('function doGet(') < 0) {
    throw new Error('O arquivo baixado do GitHub veio incompleto. Nada foi alterado. Tente de novo em alguns minutos.');
  }
  const r = instalarCodigo_(codigo, 'Sistema ' + nova);
  if (r.anterior) PropertiesService.getScriptProperties().setProperty('IMPLANTACAO_ANTERIOR', JSON.stringify({ versao: VERSAO_SISTEMA, numero: r.anterior }));
  return { nova, notas: info.notas || '' };
}

/** Chamada de hora em hora (junto com a verificação do Drive). Avisa por e-mail quando atualiza. */
function atualizarSozinho_() {
  const p = PropertiesService.getScriptProperties();
  if (p.getProperty('ATUALIZACAO_AUTOMATICA') === 'nao') return;
  try {
    const r = atualizarDoGitHub_();
    if (!r) return;
    p.deleteProperty('ERRO_ATUALIZACAO');
    try {
      MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Sistema de aprovações atualizado (versão ' + r.nova + ')',
        'O sistema de aprovações se atualizou sozinho para a versão ' + r.nova + '.\n\n' + r.notas +
        '\n\nOs links dos clientes continuam os mesmos. Se algo estiver errado, use na planilha: Aprovações → Desfazer última atualização.');
    } catch (e) { /* sem e-mail: segue */ }
  } catch (e) {
    // anota o erro uma vez só (não manda e-mail a cada hora)
    const msg = String((e && e.message) || e).slice(0, 300);
    if (p.getProperty('ERRO_ATUALIZACAO') !== msg) { p.setProperty('ERRO_ATUALIZACAO', msg); console.error('Atualização automática: ' + msg); }
  }
}

/**
 * Rode esta função UMA VEZ pelo editor (botão Executar), depois de colar o código e o appsscript.json:
 * o Google pede a permissão nova (para o sistema se atualizar) e ela fica valendo.
 */
function autorizarSistema() {
  apiScript_('get', '/content');
  idImplantacao_();
  console.log('Tudo certo: o sistema já pode se atualizar sozinho. Agora faça Implantar → Gerenciar implantações → lápis → Nova versão → Implantar.');
}

function menuAtualizarSistema() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    let cancelou = false;
    const r = atualizarDoGitHub_((nova, notas) => {
      const ok = ui.alert('Atualizar sistema',
        'Versão instalada: ' + VERSAO_SISTEMA + '\nVersão nova: ' + nova + '\n\n' + notas +
        '\n\nOs links dos clientes continuam os mesmos. Atualizar agora?', ui.ButtonSet.YES_NO);
      cancelou = ok !== ui.Button.YES;
      return !cancelou;
    });
    if (cancelou) return;
    if (!r) {
      ui.alert('Atualizar sistema', 'O sistema já está na versão mais recente (' + VERSAO_SISTEMA + ').', ui.ButtonSet.OK);
      return;
    }
    const nova = r.nova;
    ui.alert('Atualizar sistema', 'Pronto! O sistema foi atualizado para a versão ' + nova + ' e já está no ar.\n\n' +
      'Feche e abra a planilha para o menu também se atualizar.\n\nSe algo der errado: Aprovações → Desfazer última atualização.', ui.ButtonSet.OK);
  });
}

function menuDesfazerAtualizacao() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const p = PropertiesService.getScriptProperties();
    const ant = JSON.parse(p.getProperty('IMPLANTACAO_ANTERIOR') || 'null');
    if (!ant) { ui.alert('Desfazer atualização', 'Não há atualização para desfazer.', ui.ButtonSet.OK); return; }
    const ok = ui.alert('Desfazer atualização', 'Voltar o sistema para a versão ' + ant.versao + '?', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
    const antigo = apiScript_('get', '/content?versionNumber=' + ant.numero);
    const arq = (antigo.files || []).find((f) => f.type === 'SERVER_JS' && /const VERSAO_SISTEMA\s*=/.test(f.source || ''));
    if (!arq) throw new Error('Não encontrei o código da versão anterior.');
    instalarCodigo_(arq.source, 'Sistema ' + ant.versao + ' (desfeito)');
    p.deleteProperty('IMPLANTACAO_ANTERIOR');
    ui.alert('Desfazer atualização', 'Pronto! O sistema voltou para a versão ' + ant.versao + '. Feche e abra a planilha.', ui.ButtonSet.OK);
  });
}

/** Executa uma ação do menu mostrando erros em português, numa caixa de aviso. */
function comAviso_(fn) {
  try {
    return fn();
  } catch (err) {
    SpreadsheetApp.getUi().alert('Aprovações', String(err.message || err), SpreadsheetApp.getUi().ButtonSet.OK);
  }
}

function menuGerarLink() {
  comAviso_(() => {
    const { sh, row } = linhaSelecionada_();
    const r = gerarLink_(sh, row);
    const ui = SpreadsheetApp.getUi();
    if (r.fatal) {
      ui.alert('Não foi possível gerar o link', r.texto, ui.ButtonSet.OK);
    } else {
      ui.alert('Link gerado',
        r.texto + '\n\nLink para o cliente:\n' + (r.curto || r.url) +
        '\n\nPróximo passo: Aprovações → Abrir prévia, e depois Copiar mensagem para o cliente.',
        ui.ButtonSet.OK);
    }
  });
}

function menuValidarPasta() {
  comAviso_(() => {
    const { sh, row } = linhaSelecionada_();
    const d = lerLinha_(sh, row);
    if (!d.linkPasta) throw new Error('Cole o link da pasta do Drive na coluna "Link da pasta".');
    const v = validarPasta_(d.linkPasta);
    anotarValidacao_(sh, row, d.m, v.texto);
    SpreadsheetApp.getUi().alert('Validação da pasta', v.texto, SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

function menuAbrirPrevia() {
  comAviso_(() => {
    const { sh, row } = linhaSelecionada_();
    const d = lerLinha_(sh, row);
    if (!d.token || !d.linkAprovacao) throw new Error('Esta linha ainda não tem link. Use antes: Aprovações → Gerar link desta linha.');
    const url = d.linkAprovacao + '&preview=1';
    const html = HtmlService.createHtmlOutput(
      '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5">' +
      '<p>A prévia mostra a página exatamente como o cliente vai ver. Na prévia, o envio de respostas fica desativado e a visita não muda o status.</p>' +
      '<p><a href="' + escHtml_(url) + '" target="_blank" style="display:inline-block;background:#111;color:#fff;padding:10px 16px;border-radius:6px;text-decoration:none">Abrir prévia em nova aba</a></p>' +
      '<p style="color:#666;font-size:12px">Para ver no celular, mande o link de aprovação para você mesma e acrescente <b>&amp;preview=1</b> no final.</p>' +
      '<script>try{window.open(' + JSON.stringify(url) + ',"_blank")}catch(e){}</script></div>'
    ).setWidth(420).setHeight(220);
    SpreadsheetApp.getUi().showModalDialog(html, 'Prévia');
  });
}

function menuCopiarMensagem() {
  comAviso_(() => {
    const { sh, row } = linhaSelecionada_();
    const d = lerLinha_(sh, row);
    if (!d.linkAprovacao) throw new Error('Esta linha ainda não tem link. Use antes: Aprovações → Gerar link desta linha.');
    const est = montarEstrutura_(d.pastaId);
    const msg = mensagemParaCliente_(d, est);
    const html = HtmlService.createHtmlOutput(
      '<div style="font-family:Arial,sans-serif;font-size:13px">' +
      '<textarea id="t" style="width:100%;height:190px;font:14px/1.45 Arial,sans-serif;padding:8px;box-sizing:border-box">' + escHtml_(msg) + '</textarea>' +
      '<p style="display:flex;gap:8px;align-items:center;margin:10px 0 0">' +
      '<button id="b" style="background:#111;color:#fff;border:0;border-radius:6px;padding:9px 14px;cursor:pointer">Copiar mensagem</button>' +
      '<span id="s" style="color:#0F5132"></span></p>' +
      '<p style="color:#666">Os asteriscos deixam o texto em negrito no WhatsApp.</p>' +
      '<script>var t=document.getElementById("t");t.focus();t.select();' +
      'document.getElementById("b").onclick=function(){t.select();var ok=false;try{ok=document.execCommand("copy")}catch(e){}' +
      'if(navigator.clipboard){navigator.clipboard.writeText(t.value).then(function(){document.getElementById("s").textContent="Copiada!"},function(){document.getElementById("s").textContent=ok?"Copiada!":"Use Ctrl+C / Cmd+C"})}' +
      'else{document.getElementById("s").textContent=ok?"Copiada!":"Use Ctrl+C / Cmd+C"}};</script></div>'
    ).setWidth(520).setHeight(330);
    SpreadsheetApp.getUi().showModalDialog(html, 'Mensagem para o cliente');
  });
}

// ------------------------------------------------------------
//  ORGANIZAÇÃO: "Ver respostas" e arquivo
// ------------------------------------------------------------

/** Nome que identifica um projeto nas listas: "Cliente – Ação – Versão". */
function rotuloProjeto_(d) {
  return [d.cliente || 'Sem cliente', d.acao || 'Sem ação', d.versao].filter(String).join(' – ');
}

function prepararAbaVer_(ss) {
  let sh = ss.getSheetByName(ABA_VER);
  if (!sh) sh = ss.insertSheet(ABA_VER, 1);
  sh.getRange('A1').setValue('Ver respostas de um projeto').setFontSize(16).setFontWeight('bold');
  sh.getRange('A2').setValue('Escolha o projeto na lista ao lado. As respostas aparecem embaixo, da mais nova para a mais antiga.').setFontColor('#666666');
  sh.getRange('A3:A6').setValues([['Projeto'], ['Status'], ['Última resposta'], ['Página do cliente']]).setFontWeight('bold');
  sh.getRange('B3').setBackground('#FFF6DC').setFontWeight('bold');
  sh.setColumnWidth(1, 150); sh.setColumnWidth(2, 260); sh.setColumnWidth(3, 190); sh.setColumnWidth(4, 150);
  sh.setColumnWidth(5, 130); sh.setColumnWidth(6, 260); sh.setColumnWidth(7, 320); sh.setColumnWidth(8, 220);
  sh.setHiddenGridlines(true);
  atualizarListaProjetos_();
}

/** Atualiza a lista de projetos do menu suspenso da aba "Ver respostas". */
function atualizarListaProjetos_() {
  const ss = planilha_();
  const sh = ss.getSheetByName(ABA_VER);
  if (!sh) return;
  const p = abaProjetos_();
  const nomes = [];
  for (let row = 2; row <= p.getLastRow(); row++) {
    const d = lerLinha_(p, row);
    if (d.token) nomes.push(rotuloProjeto_(d));
  }
  const lista = nomes.reverse().slice(0, 450); // mais novos primeiro
  if (!lista.length) { sh.getRange('B3').clearDataValidations(); return; }
  sh.getRange('B3').setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(lista, true).setAllowInvalid(true).build());
}

/** Mostra na aba "Ver respostas" as respostas do projeto escolhido. */
function mostrarRespostas_(rotulo) {
  const ss = planilha_();
  const sh = ss.getSheetByName(ABA_VER);
  if (!sh) return;
  const ini = 8;
  if (sh.getMaxRows() >= ini) sh.getRange(ini, 1, sh.getMaxRows() - ini + 1, Math.max(sh.getMaxColumns(), 8)).clear();
  sh.getRange('B4:B6').clearContent();
  if (!rotulo) return;
  const p = abaProjetos_();
  let d = null;
  for (let row = 2; row <= p.getLastRow(); row++) {
    const x = lerLinha_(p, row);
    if (x.token && rotuloProjeto_(x) === rotulo) { d = x; break; }
  }
  if (!d) { sh.getRange('B4').setValue('Projeto não encontrado (pode ter sido arquivado).'); return; }
  sh.getRange('B4:B6').setValues([[d.status], [''], [d.linkCurto || d.linkAprovacao]]);
  sh.getRange('B5').setValue(String(lerLinhaValor_(p, d.row, d.m, 'Última resposta') || '—'));

  const colunas = ['Data/hora', 'Respondido por', 'Peça', 'Tela/card', 'Decisão', 'Trecho comentado', 'Comentário', 'Fotos enviadas'];
  const shR = ss.getSheetByName(ABA_RESPOSTAS);
  let linhas = [];
  if (shR && shR.getLastRow() > 1) {
    const mR = mapaColunas_(shR);
    const vals = shR.getRange(2, 1, shR.getLastRow() - 1, shR.getLastColumn()).getValues();
    linhas = vals.filter((v) => String(v[mR['Token'] - 1]) === d.token)
      .map((v) => colunas.map((c) => (mR[c] ? v[mR[c] - 1] : '')));
    linhas.sort((a, b) => (b[0] instanceof Date ? b[0].getTime() : 0) - (a[0] instanceof Date ? a[0].getTime() : 0));
  }
  sh.getRange(ini, 1, 1, colunas.length).setValues([colunas]).setFontWeight('bold').setBackground('#111111').setFontColor('#FFFFFF');
  if (!linhas.length) {
    sh.getRange(ini + 1, 1).setValue('Ainda não há respostas deste projeto.').setFontColor('#666666');
    return;
  }
  const faixa = sh.getRange(ini + 1, 1, linhas.length, colunas.length);
  faixa.setValues(linhas).setWrap(true).setVerticalAlignment('top');
  sh.getRange(ini + 1, 1, linhas.length, 1).setNumberFormat('dd/mm/yyyy hh:mm');
  linhas.forEach((l, i) => {
    if (String(l[4]).indexOf('Ajuste') >= 0) sh.getRange(ini + 1 + i, 5).setBackground('#FCE8D8');
    else if (String(l[4]).indexOf('Aprovado') >= 0) sh.getRange(ini + 1 + i, 5).setBackground('#DDF3E4');
  });
}

function lerLinhaValor_(sh, row, m, nome) {
  return m[nome] ? sh.getRange(row, m[nome]).getValue() : '';
}

/** Abre a aba Respostas filtrada só com o projeto da linha selecionada. */
function menuVerRespostas() {
  comAviso_(() => {
    const { sh, row } = linhaSelecionada_();
    const d = lerLinha_(sh, row);
    if (!d.token) throw new Error('Esta linha ainda não tem link de aprovação, então não tem respostas.');
    const ss = planilha_();
    const shR = ss.getSheetByName(ABA_RESPOSTAS);
    if (!shR || shR.getLastRow() < 2) throw new Error('Ainda não há nenhuma resposta na aba Respostas.');
    if (shR.isSheetHidden()) shR.showSheet();
    const mR = mapaColunas_(shR);
    const tokens = shR.getRange(2, mR['Token'], shR.getLastRow() - 1, 1).getValues();
    const qtd = tokens.filter((t) => String(t[0]) === d.token).length;
    if (!qtd) throw new Error('O projeto "' + rotuloProjeto_(d) + '" ainda não tem respostas.');
    if (shR.getFilter()) shR.getFilter().remove();
    const filtro = shR.getRange(1, 1, shR.getLastRow(), shR.getLastColumn()).createFilter();
    filtro.setColumnFilterCriteria(mR['Token'], SpreadsheetApp.newFilterCriteria().whenTextEqualTo(d.token).build());
    ss.setActiveSheet(shR);
    shR.getRange('A1').activate();
    ss.toast(qtd + ' resposta(s) de ' + rotuloProjeto_(d) + '. Para ver tudo de novo: Aprovações → Mostrar todas as respostas.', 'Respostas filtradas', 8);
  });
}

/** Tira o filtro da aba Respostas. */
function menuMostrarTodas() {
  comAviso_(() => {
    const ss = planilha_();
    const shR = ss.getSheetByName(ABA_RESPOSTAS);
    if (!shR) throw new Error('A aba Respostas não existe.');
    if (shR.getFilter()) shR.getFilter().remove();
    ss.setActiveSheet(shR);
    ss.toast('Mostrando todas as respostas.', 'Respostas', 4);
  });
}

/**
 * Move projetos encerrados ("Ativo" desmarcado) e as respostas deles para as abas de arquivo.
 * Faz tudo em bloco (lê tudo, separa, regrava), para ser rápido mesmo com muitas linhas.
 * Também leva respostas "órfãs" (de projetos que já não estão na aba Projetos).
 */
function menuArquivar() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const ss = planilha_();
    const sh = abaProjetos_();
    const m = mapaColunas_(sh);
    const largura = sh.getLastColumn();
    const nLinhas = Math.max(sh.getLastRow() - 1, 0);
    const dados = nLinhas ? sh.getRange(2, 1, nLinhas, largura).getValues() : [];
    const tok = (l) => String(l[m['Token'] - 1] || '').trim();
    const vazia = (l) => !String(l[m['Cliente'] - 1] || '').trim() && !String(l[m['Link da pasta'] - 1] || '').trim() && !tok(l);
    const sai = dados.filter((l) => tok(l) && l[m['Ativo'] - 1] !== true);
    const fica = dados.filter((l) => !(tok(l) && l[m['Ativo'] - 1] !== true) && !vazia(l));
    const tokensQueFicam = {};
    fica.forEach((l) => { if (tok(l)) tokensQueFicam[tok(l)] = true; });

    const shR = ss.getSheetByName(ABA_RESPOSTAS);
    const mR = shR ? mapaColunas_(shR) : {};
    const largR = shR ? shR.getLastColumn() : 0;
    const nR = shR ? Math.max(shR.getLastRow() - 1, 0) : 0;
    const resp = nR ? shR.getRange(2, 1, nR, largR).getValues() : [];
    const tokR = (l) => String(l[mR['Token'] - 1] || '').trim();
    const respSai = resp.filter((l) => tokR(l) && !tokensQueFicam[tokR(l)]);
    const respFica = resp.filter((l) => !(tokR(l) && !tokensQueFicam[tokR(l)]) && l.some((c) => String(c).trim()));

    if (!sai.length && !respSai.length) {
      ui.alert('Nada para arquivar', 'Não há projetos encerrados. Para encerrar um projeto, desmarque a caixa "Ativo" na linha dele.', ui.ButtonSet.OK);
      return;
    }
    const ok = ui.alert('Arquivar projetos encerrados',
      sai.length + ' projeto(s) com "Ativo" desmarcado e ' + respSai.length + ' resposta(s) vão para as abas "' + ABA_ARQ_PROJ + '" e "' + ABA_ARQ_RESP + '".\n\nOs links desses projetos continuam encerrados. Continuar?',
      ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;

    const garantirAba = (nome, origem) => {
      let a = ss.getSheetByName(nome);
      if (!a) {
        a = ss.insertSheet(nome);
        const cab = origem.getRange(1, 1, 1, origem.getLastColumn()).getValues();
        a.getRange(1, 1, 1, cab[0].length).setValues(cab);
        estilizarCabecalho_(a);
      }
      return a;
    };
    // 1) copia para o arquivo
    if (sai.length) {
      const arqP = garantirAba(ABA_ARQ_PROJ, sh);
      arqP.getRange(arqP.getLastRow() + 1, 1, sai.length, largura).setValues(sai);
    }
    if (respSai.length) {
      const arqR = garantirAba(ABA_ARQ_RESP, shR);
      arqR.getRange(arqR.getLastRow() + 1, 1, respSai.length, largR).setValues(respSai);
    }
    // 2) regrava as abas só com o que fica (em bloco)
    if (nLinhas) {
      sh.getRange(2, 1, nLinhas, largura).clearContent().clearNote();
      if (fica.length) sh.getRange(2, 1, fica.length, largura).setValues(fica);
    }
    if (nR) {
      shR.getRange(2, 1, nR, largR).clearContent();
      if (respFica.length) shR.getRange(2, 1, respFica.length, largR).setValues(respFica);
    }
    if (shR && shR.getFilter()) shR.getFilter().remove();
    ui.alert('Arquivado', sai.length + ' projeto(s) e ' + respSai.length + ' resposta(s) foram para as abas de arquivo.', ui.ButtonSet.OK);
  });
}

/** Apaga as respostas de um link (útil depois de testes): volta tudo para "Aguardando". */
function menuLimparRespostas() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const { sh, row } = linhaSelecionada_();
    const d = lerLinha_(sh, row);
    if (!d.token) throw new Error('Esta linha ainda não tem link de aprovação.');
    const ok = ui.alert('Limpar respostas',
      'Vou apagar todas as respostas de "' + [d.cliente, d.acao].filter(String).join(' – ') + '"' + (d.versao ? ' (' + d.versao + ')' : '') + ':\n\n' +
      '• as marcações ✅/✏️ e comentários que aparecem na página;\n• as linhas deste projeto na aba Respostas;\n• o status volta para "Aguardando".\n\n' +
      'As fotos enviadas pelo cliente continuam no Drive. Continuar?', ui.ButtonSet.YES_NO);
    if (ok !== ui.Button.YES) return;
    // estado (o que a página mostra como "respondido")
    salvarEstado_(d.token, { items: {}, reset: Date.now() });
    // linhas da aba Respostas deste link
    const shR = planilha_().getSheetByName(ABA_RESPOSTAS);
    let apagadas = 0;
    if (shR && shR.getLastRow() > 1) {
      const mR = mapaColunas_(shR);
      const toks = shR.getRange(2, mR['Token'], shR.getLastRow() - 1, 1).getValues();
      for (let i = toks.length - 1; i >= 0; i--) {
        if (String(toks[i][0]) === d.token) { shR.deleteRow(i + 2); apagadas++; }
      }
    }
    escrever_(sh, row, d.m, 'Status', STATUS.AGUARDANDO);
    escrever_(sh, row, d.m, 'Última resposta', '');
    ui.alert('Pronto', 'Respostas limpas (' + apagadas + ' linha(s) apagada(s) da aba Respostas). Recarregue a página de aprovação para ver tudo zerado.', ui.ButtonSet.OK);
  });
}

function menuVerificarAlteracoes() {
  comAviso_(() => {
    const n = verificarAlteracoes_();
    SpreadsheetApp.getUi().alert('Verificação concluída',
      n ? n + ' projeto(s) mudaram para "Alterado após aprovação".' : 'Nenhuma alteração nova depois das respostas dos clientes.',
      SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

// ------------------------------------------------------------
//  LEITURA E ESCRITA NA ABA "PROJETOS"
// ------------------------------------------------------------

/** Planilha do sistema (funciona também quando o Web App é executado). */
function planilha_() {
  let ss = null;
  try { ss = SpreadsheetApp.getActiveSpreadsheet(); } catch (e) { /* sem planilha ativa */ }
  if (ss) return ss;
  const id = PropertiesService.getScriptProperties().getProperty('PLANILHA_ID');
  if (!id) throw new Error('Planilha não encontrada. Rode Aprovações → Configuração → Preparar planilha.');
  return SpreadsheetApp.openById(id);
}

function abaProjetos_() {
  const sh = planilha_().getSheetByName(ABA_PROJETOS);
  if (!sh) throw new Error('A aba "Projetos" não existe. Rode Aprovações → Configuração → Preparar planilha.');
  return sh;
}

/** Mapa { nome da coluna: número da coluna }. */
function mapaColunas_(sh) {
  const ultima = Math.max(sh.getLastColumn(), 1);
  const cab = sh.getRange(1, 1, 1, ultima).getValues()[0];
  const m = {};
  cab.forEach((v, i) => { if (v) m[String(v).trim()] = i + 1; });
  // nomes alternativos que o time pode ter usado
  const apelidos = { 'Link curto': ['Link encurtado', 'Link Curto', 'Link curto (tinyurl)', 'Link encurtado (tinyurl)'] };
  Object.keys(apelidos).forEach((k) => {
    if (!m[k]) apelidos[k].forEach((a) => { if (!m[k] && m[a]) m[k] = m[a]; });
  });
  return m;
}

/** Lê uma linha da aba Projetos e devolve um objeto com nomes amigáveis. */
function lerLinha_(sh, row) {
  const m = mapaColunas_(sh);
  const vals = sh.getRange(row, 1, 1, Math.max(sh.getLastColumn(), 1)).getValues()[0];
  const g = (nome) => (m[nome] ? vals[m[nome] - 1] : '');
  const linkPasta = String(g('Link da pasta') || '').trim();
  return {
    sh, row, m,
    cliente: String(g('Cliente') || '').trim(),
    acao: String(g('Ação') || '').trim(),
    // "Parceria paga com" usa o @ da coluna Cliente (ex.: @sculptrabrasil; sem @, vira minúsculo e sem espaços)
    parceria: String(g('Cliente') || '').trim() ? '@' + semAcento_(String(g('Cliente')).trim().replace(/^@/, '')).replace(/[^a-z0-9._]/g, '') : '',
    collab: g('Collab') === true,
    // Perfis do post: os da coluna "Perfil Instagram" (ex.: "@voguebrasil, @gqbrasil, @glamourbrasil");
    // vazia = os @ oficiais da revista. Posts conjuntos ("Vogue e GQ"…) têm 2 ou 3 perfis.
    perfil: listaDePerfis_(g('Perfil Instagram'), g('Revista'))[0],
    perfil2: listaDePerfis_(g('Perfil Instagram'), g('Revista'))[1] || '',
    perfil3: listaDePerfis_(g('Perfil Instagram'), g('Revista'))[2] || '',
    revista: detectarRevista_(g('Revista'), g('Perfil Instagram')),
    responsavel: String(g('Responsável') || '').trim(),
    email: String(g('E-mail do responsável') || '').trim(),
    whats: String(g('WhatsApp do responsável') || '').trim(),
    veiculacao: g('Veiculação'),
    prazo: g('Prazo de aprovação'),
    versao: String(g('Versão') || '').trim(), // coluna opcional (foi retirada da planilha padrão)
    mudou: String(g('O que mudou nesta versão') || '').trim(),
    linkPasta,
    pastaId: extrairIdPasta_(linkPasta),
    linkAprovacao: String(g('Link de aprovação') || '').trim(),
    linkCurto: String(g('Link curto') || '').trim(),
    status: String(g('Status') || ''),
    ativo: g('Ativo') === true,
    token: String(g('Token') || '').trim(),
  };
}

/**
 * Resultado da leitura da pasta (OK, avisos ou erro): fica como nota na célula de Status
 * (passe o mouse para ver). Se a planilha ainda tiver a coluna "Validação", grava lá também.
 */
function anotarValidacao_(sh, row, m, texto) {
  if (m['Status']) sh.getRange(row, m['Status']).setNote(texto || null);
  if (m['Validação']) sh.getRange(row, m['Validação']).setValue(texto);
}

function escrever_(sh, row, m, nome, valor) {
  if (m[nome]) sh.getRange(row, m[nome]).setValue(valor);
}

function linhaSelecionada_() {
  const sh = SpreadsheetApp.getActiveSheet();
  if (sh.getName() !== ABA_PROJETOS) throw new Error('Vá para a aba "Projetos" e clique em qualquer célula da linha do projeto.');
  const row = sh.getActiveRange().getRow();
  if (row < 2) throw new Error('Clique numa linha de projeto (da linha 2 para baixo).');
  return { sh, row };
}

/** Aba "Equipe": nome e e-mail de quem recebe os avisos. Cria com o time inicial, se não existir. */
function prepararAbaEquipe_(ss) {
  let eq = ss.getSheetByName(ABA_EQUIPE);
  if (!eq) {
    eq = ss.insertSheet(ABA_EQUIPE);
    eq.getRange(1, 1, 1, 2).setValues([['Nome', 'E-mail']]);
    eq.getRange(2, 1, 3, 2).setValues([
      ['Chicca', 'mchicca@globocondenast.com.br'],
      ['Mariane', 'merocha@globocondenast.com.br'],
      ['Mariana', 'mgsilva@globocondenast.com.br'],
    ]);
    estilizarCabecalho_(eq);
    eq.setColumnWidth(1, 180); eq.setColumnWidth(2, 300);
    eq.getRange('D1').setValue('Para incluir alguém: escreva o nome e o e-mail na próxima linha. O nome aparece na lista da coluna "Responsável" da aba Projetos.').setFontColor('#666666');
  }
  return eq;
}

/** Preenche o "E-mail do responsável" a partir do nome (aba Equipe). Não apaga e-mail escrito à mão para quem não está na Equipe. */
function preencherEmail_(sh, row, m) {
  if (!m['Responsável'] || !m['E-mail do responsável']) return;
  const nome = semAcento_(String(sh.getRange(row, m['Responsável']).getValue() || '').trim());
  if (!nome) return;
  const eq = planilha_().getSheetByName(ABA_EQUIPE);
  if (!eq || eq.getLastRow() < 2) return;
  const lista = eq.getRange(2, 1, eq.getLastRow() - 1, 2).getValues();
  const achado = lista.find((l) => semAcento_(String(l[0]).trim()) === nome);
  if (!achado || !String(achado[1]).trim()) return;
  const cel = sh.getRange(row, m['E-mail do responsável']);
  const novo = emailsComResponsavel_(cel.getValue(), String(achado[1]).trim());
  if (String(cel.getValue()).trim() !== novo) cel.setValue(novo);
}

/**
 * A célula pode ter vários e-mails: o primeiro é o do responsável, os outros são cópias.
 * Se o e-mail do responsável já está na célula, não mexe. Senão, troca só o primeiro (o do
 * responsável anterior) e mantém as cópias.
 */
function emailsComResponsavel_(atual, doResp) {
  const lista = String(atual || '').split(/[\s,;]+/).map((x) => x.trim()).filter((x) => x.indexOf('@') > 0);
  if (lista.some((x) => x.toLowerCase() === doResp.toLowerCase())) return String(atual).trim();
  const copias = lista.slice(1).filter((x, i, a) => a.indexOf(x) === i);
  return [doResp].concat(copias).join(', ');
}

/** Preenche o Perfil Instagram de todas as linhas de uma vez (rápido). */
function preencherPerfisEmBloco_(sh) {
  const m = mapaColunas_(sh);
  if (!m['Perfil Instagram'] || !m['Revista'] || sh.getLastRow() < 2) return;
  const n = sh.getLastRow() - 1;
  const rev = sh.getRange(2, m['Revista'], n, 1).getValues();
  const faixa = sh.getRange(2, m['Perfil Instagram'], n, 1);
  const perf = faixa.getValues();
  const padroes = Object.keys(PERFIL_DA_REVISTA).map((k) => PERFIL_DA_REVISTA[k]);
  let mudou = false;
  perf.forEach((l, i) => {
    const r = String(rev[i][0] || '').trim();
    if (!r) return;
    const atual = String(l[0] || '').trim().toLowerCase();
    if (atual && padroes.indexOf(atual) < 0) return;
    const novo = PERFIL_DA_REVISTA[detectarRevista_(r, '')];
    if (novo && atual !== novo) { l[0] = novo; mudou = true; }
  });
  if (mudou) faixa.setValues(perf);
}

/** Preenche o E-mail do responsável de todas as linhas de uma vez (rápido). */
function preencherEmailsEmBloco_(sh) {
  const m = mapaColunas_(sh);
  if (!m['Responsável'] || !m['E-mail do responsável'] || sh.getLastRow() < 2) return;
  const eq = planilha_().getSheetByName(ABA_EQUIPE);
  if (!eq || eq.getLastRow() < 2) return;
  const mapa = {};
  eq.getRange(2, 1, eq.getLastRow() - 1, 2).getValues().forEach((l) => { if (String(l[0]).trim() && String(l[1]).trim()) mapa[semAcento_(String(l[0]).trim())] = String(l[1]).trim(); });
  const n = sh.getLastRow() - 1;
  const nomes = sh.getRange(2, m['Responsável'], n, 1).getValues();
  const faixa = sh.getRange(2, m['E-mail do responsável'], n, 1);
  const emails = faixa.getValues();
  let mudou = false;
  emails.forEach((l, i) => {
    const e = mapa[semAcento_(String(nomes[i][0] || '').trim())];
    if (!e) return;
    const novo = emailsComResponsavel_(l[0], e);
    if (String(l[0]).trim() !== novo) { l[0] = novo; mudou = true; }
  });
  if (mudou) faixa.setValues(emails);
}

/** Escreve na planilha o @ da revista quando o Perfil Instagram está vazio (ou é o @ de outra revista). */
function preencherPerfil_(sh, row, m) {
  if (!m['Perfil Instagram'] || !m['Revista']) return;
  const rev = String(sh.getRange(row, m['Revista']).getValue() || '').trim();
  if (!rev) return;
  const cel = sh.getRange(row, m['Perfil Instagram']);
  const atual = String(cel.getValue() || '').trim().toLowerCase();
  const padroes = Object.keys(PERFIL_DA_REVISTA).map((k) => PERFIL_DA_REVISTA[k]);
  if (atual && padroes.indexOf(atual) < 0) return; // perfil personalizado: não mexe
  const novo = PERFIL_DA_REVISTA[detectarRevista_(rev, '')];
  if (novo && atual !== novo) cel.setValue(novo);
}

const PERFIL_DA_REVISTA = { vogue: '@voguebrasil', vogueenoiva: '@voguebrasil, @voguenoiva', voguegq: '@voguebrasil, @gqbrasil', voguegqglamour: '@voguebrasil, @gqbrasil, @glamourbrasil', voguenoiva: '@voguenoiva', gq: '@gqbrasil', glamour: '@glamourbrasil', casavogue: '@casavoguebrasil' };

/** Revista (título) da matéria: pela coluna "Revista" ou, se vazia, pelo Perfil Instagram. */
function detectarRevista_(coluna, perfil) {
  const s = semAcento_(String(coluna || '').trim() || perfil).replace(/[^a-z]/g, '');
  if (/casavogue/.test(s)) return 'casavogue';
  if (/vogue.*e.*vogue.*noiva|voguebrasil.*voguenoiva|vogue\+?noiva$/.test(s) && /vogue.*vogue|brasil/.test(s)) return 'vogueenoiva';
  if (/voguenoiva|noiva/.test(s)) return 'voguenoiva';
  if (/vogue/.test(s) && /gq/.test(s) && /glamour/.test(s)) return 'voguegqglamour';
  if (/glamour/.test(s)) return 'glamour';
  if (/vogue/.test(s) && /gq/.test(s)) return 'voguegq';
  if (/gq/.test(s)) return 'gq';
  if (/vogue/.test(s)) return 'vogue';
  return 'vogue'; // sem pista nenhuma: usa Vogue (preencha a coluna "Revista" para trocar)
}

/** Lista de perfis do post: os escritos na coluna (separados por vírgula ou "e"); se faltar algum, completa com os da revista. */
function listaDePerfis_(coluna, revista) {
  const padrao = String(PERFIL_DA_REVISTA[detectarRevista_(revista, '')] || '@voguebrasil').split(/\s*,\s*/);
  const txt = String(coluna || '').trim();
  if (!txt) return padrao;
  const escritos = /instagram\.com/i.test(txt) ? [normalizarPerfil_(txt)]
    : txt.split(/[\s,;]+/).filter((t) => t && !/^(e|and|&)$/i.test(t)).map(normalizarPerfil_);
  // Coluna com 1 perfil só num post conjunto (linhas antigas): completa com os outros perfis da revista
  return escritos.length === 1 && padrao.length > 1 && escritos[0].toLowerCase() === padrao[0] ? padrao : escritos;
}

function normalizarPerfil_(v) {
  let s = String(v || '').trim().replace(/^https?:\/\/(www\.)?instagram\.com\//i, '').replace(/\/.*$/, '');
  if (!s) return '@perfil';
  return s.charAt(0) === '@' ? s : '@' + s;
}

/** Aceita link de pasta do Drive (vários formatos) ou só o ID. */
function extrairIdPasta_(link) {
  const s = String(link || '').trim();
  if (!s) return '';
  let m = s.match(/\/folders\/([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  m = s.match(/[?&]id=([a-zA-Z0-9_-]{10,})/);
  if (m) return m[1];
  if (/^[a-zA-Z0-9_-]{20,}$/.test(s)) return s;
  return '';
}

function novoToken_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

/** Endereço do Web App publicado (termina em /exec). */
/**
 * Link que vai para o cliente. Com a página externa configurada (GitHub), o link abre por ela
 * (não depende da conta Google do cliente); sem ela, abre direto no Web App.
 */
function linkDoCliente_(token) {
  const exec = urlWebApp_();
  const ext = PropertiesService.getScriptProperties().getProperty('PAGINA_EXTERNA');
  const id = (exec.match(/\/s\/([\w-]+)\/exec/) || [])[1];
  if (ext && id) return ext + '?a=' + id + '&p=' + token;
  return exec + '?p=' + token;
}

function urlWebApp_() {
  const salvo = PropertiesService.getScriptProperties().getProperty('WEBAPP_URL');
  if (salvo) return salvo;
  let u = '';
  try { u = ScriptApp.getService().getUrl() || ''; } catch (e) { /* ainda não publicado */ }
  if (/\/exec$/.test(u)) return u;
  throw new Error('O Web App ainda não foi publicado ou o endereço não foi informado.\n\n' +
    'Siga o passo "Publicar a página" do guia e depois use Aprovações → Configuração → Informar endereço do Web App.');
}

// ------------------------------------------------------------
//  GERAR LINK E VALIDAR
// ------------------------------------------------------------

/** Valida a pasta e devolve { fatal, texto, est }. */
function validarPasta_(link) {
  const id = extrairIdPasta_(link);
  if (!id) return { fatal: true, texto: '❌ Link da pasta inválido. Copie o link da pasta no Drive (Compartilhar → Copiar link).' };
  const est = montarEstrutura_(id, { semCache: true });
  if (est.fatal) return { fatal: true, texto: '❌ ' + est.fatal, est };
  const base = est.totais.pecas + (est.totais.pecas === 1 ? ' peça, ' : ' peças, ') +
    est.totais.telas + (est.totais.telas === 1 ? ' tela' : ' telas');
  if (!est.avisos.length) return { fatal: false, texto: 'OK – ' + base, est };
  return { fatal: false, texto: '⚠️ ' + base + '. Avisos: ' + est.avisos.join(' · '), est };
}

/**
 * Cria um link curto e legível no TinyURL, ex.: tinyurl.com/vogue-huawei-freebuds-v1.
 * Se o nome já existir, tenta com -2, -3…; em último caso, usa um link curto aleatório.
 */
/** Nome legível para o link curto próprio (revista-cliente-ação), sem repetir o de outra linha. */
function apelidoUnico_(sh, m, row, d) {
  const limpar = (t) => semAcento_(t).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
  const rev = { vogueenoiva: 'vogue-noiva', voguegq: 'vogue-gq', voguegqglamour: 'vogue-gq-glamour', voguenoiva: 'voguenoiva' }[d.revista] || d.revista || 'vogue';
  const palavras = [rev].concat(limpar(d.cliente).split('-'), limpar(d.acao).split('-'), limpar(d.versao || '').split('-')).filter(Boolean);
  let base = '';
  palavras.forEach((w, i) => { const t = base ? base + '-' + w : w; if (i === 0 || t.length <= 40) base = t; });
  if (base.length < 3) base = (base + '-aprov').replace(/^-/, '');
  const usados = {};
  if (sh.getLastRow() >= 2) {
    sh.getRange(2, m['Link curto'], sh.getLastRow() - 1, 1).getValues().forEach((l, i) => {
      const a = (String(l[0]).match(/[?&]c=([a-z0-9-]+)/) || [])[1];
      if (a && i + 2 !== row) usados[a] = true;
    });
  }
  let apelido = base, n = 2;
  while (usados[apelido]) apelido = base + '-' + (n++);
  return apelido;
}

/** Link curto próprio (?c=apelido): acha o código (token) da linha que tem esse link curto. */
function tokenPeloCurto_(apelido) {
  apelido = String(apelido || '').toLowerCase();
  if (!/^[a-z0-9-]{2,60}$/.test(apelido)) return '';
  const cache = CacheService.getScriptCache();
  const salvo = cache.get('curto:' + apelido);
  if (salvo) return salvo;
  const sh = abaProjetos_();
  const m = mapaColunas_(sh);
  if (!m['Link curto'] || !m['Token'] || sh.getLastRow() < 2) return '';
  const n = sh.getLastRow() - 1;
  const curtos = sh.getRange(2, m['Link curto'], n, 1).getValues();
  const tokens = sh.getRange(2, m['Token'], n, 1).getValues();
  for (let i = 0; i < n; i++) {
    const a = (String(curtos[i][0]).match(/[?&]c=([a-z0-9-]+)/) || [])[1];
    if (a === apelido && /^[a-f0-9]{64}$/.test(String(tokens[i][0]))) {
      cache.put('curto:' + apelido, String(tokens[i][0]), 120);
      return String(tokens[i][0]);
    }
  }
  return '';
}

function criarLinkCurto_(url, d) {
  const limpar = (t) => semAcento_(t).replace(/[^a-z0-9]+/g, '-').replace(/^-+|-+$/g, '');
  // revista-cliente-acao-versao, só com palavras inteiras (a versão sempre entra)
  const fim = limpar(d.versao || '');
  const palavras = [{ vogueenoiva: 'vogue-noiva', voguegq: 'vogue-gq', voguegqglamour: 'vogue-gq-glamour', voguenoiva: 'voguenoiva' }[d.revista] || d.revista || 'vogue'].concat(limpar(d.cliente).split('-'), limpar(d.acao).split('-')).filter(Boolean);
  let base = '';
  palavras.forEach((w, i) => {
    const tent = base ? base + '-' + w : w;
    if (i === 0 || (tent + (fim ? '-' + fim : '')).length <= 28) base = tent; // sobra espaço para -2, -3…
  });
  if (fim) base = base + '-' + fim;
  if (base.length < 5) base = (base + '-aprov').slice(0, 27);
  const pedir = (alias) => {
    const q = 'https://tinyurl.com/api-create.php?url=' + encodeURIComponent(url) + (alias ? '&alias=' + encodeURIComponent(alias) : '');
    const r = UrlFetchApp.fetch(q, { muteHttpExceptions: true });
    const t = r.getContentText().trim();
    return r.getResponseCode() === 200 && /^https?:\/\/tinyurl\.com\/\S+$/.test(t) ? t.replace(/^http:/, 'https:') : '';
  };
  for (let i = 1; i <= 6; i++) {
    const alias = i === 1 ? base : base + '-' + i;
    const t = pedir(alias);
    if (t) return t;
  }
  const t = pedir('');
  if (t) return t;
  throw new Error('o TinyURL não respondeu');
}

/** Valida, cria o token e preenche o link de aprovação de uma linha. */
function gerarLink_(sh, row) {
  PropertiesService.getScriptProperties().setProperty('PLANILHA_ID', planilha_().getId());
  const d = lerLinha_(sh, row);
  if (!d.linkPasta) throw new Error('Cole o link da pasta do Drive na coluna "Link da pasta".');
  const v = validarPasta_(d.linkPasta);
  anotarValidacao_(sh, row, d.m, v.texto);
  if (v.fatal) {
    escrever_(sh, row, d.m, 'Status', STATUS.ERRO);
    return v;
  }
  if (d.collab && !d.parceria) {
    v.texto += ' · "Collab" está marcado, mas a coluna "Cliente" está vazia';
    anotarValidacao_(sh, row, d.m, v.texto);
  }
  // Libera por link os arquivos que o cliente abre. O doc da matéria de site (Google Docs) fica como
  // "Comentarista": o cliente edita o texto no modo sugestão e a equipe aceita ou recusa cada mudança.
  const aLiberar = [];
  (v.est.pecas || []).forEach((pc) => {
    if (pc.site && pc.site.docId) aLiberar.push({ id: pc.site.docId, oQue: 'o doc da matéria', comentar: !!pc.site.docEditavel });
    if (pc.post && pc.post.videoId) aLiberar.push({ id: pc.post.videoId, oQue: 'o vídeo de ' + pc.tipoNome });
    (pc.liberar || []).forEach((id) => aLiberar.push({ id, oQue: 'um vídeo d' + (pc.tipo === 'carrossel' ? 'o carrossel' : pc.tipo === 'instazine' ? 'o instazine' : pc.tipo === 'tiktok' ? 'o TikTok' : 'os stories') }));
  });
  aLiberar.forEach((x) => {
    const arquivoId = x.id;
    const oQue = x.oQue;
    try {
      const f = DriveApp.getFileById(arquivoId);
      const acesso = f.getSharingAccess();
      const aberto = acesso === DriveApp.Access.ANYONE_WITH_LINK || acesso === DriveApp.Access.ANYONE;
      if (x.comentar) {
        // Já deixa comentar ou editar por link? Então não mexe. Senão, abre como Comentarista.
        const perm = aberto ? f.getSharingPermission() : null;
        if (perm === DriveApp.Permission.COMMENT || perm === DriveApp.Permission.EDIT) return;
        f.setSharing(aberto ? acesso : DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.COMMENT);
        return;
      }
      // Já está aberto para quem tem o link? Então não precisa mexer.
      if (aberto) return;
      f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    } catch (e) {
      v.texto += ' · ' + oQue.charAt(0).toUpperCase() + oQue.slice(1) + ' ainda não está aberto para quem tem o link, e o sistema não tem permissão para abrir. ' +
        'Peça a quem é dono do arquivo: Compartilhar → Acesso geral → "Qualquer pessoa com o link" → ' + (x.comentar ? 'Comentarista' : 'Leitor') + '. Depois gere o link de novo';
      anotarValidacao_(sh, row, d.m, v.texto);
    }
  });
  let token = d.token;
  if (!token) {
    token = novoToken_();
    escrever_(sh, row, d.m, 'Token', token);
  }
  const url = linkDoCliente_(token);
  const mudouLink = !!d.linkAprovacao && d.linkAprovacao !== url; // ex.: passou a usar a página externa
  escrever_(sh, row, d.m, 'Link de aprovação', url);
  preencherPerfil_(sh, row, d.m);
  const ext = PropertiesService.getScriptProperties().getProperty('PAGINA_EXTERNA');
  // Com a página externa: link curto próprio, no GitHub (sem TinyURL, que algumas empresas bloqueiam).
  // Ele aponta sempre para esta linha, então não "quebra" se o código do link mudar.
  const curtoProprio = ext && d.linkCurto && d.linkCurto.indexOf(ext + '?c=') === 0;
  if (ext && d.m['Link curto'] && !curtoProprio) {
    const curto = ext + '?c=' + apelidoUnico_(sh, d.m, row, d);
    escrever_(sh, row, d.m, 'Link curto', curto);
    v.curto = curto;
  } else if (ext && curtoProprio) {
    v.curto = d.linkCurto;
  // Sem a página externa: link curto do TinyURL, criado uma vez por linha (e de novo se o link de aprovação mudou)
  } else if ((!d.linkCurto || mudouLink) && d.m['Link curto']) {
    try {
      const curto = criarLinkCurto_(url, d);
      escrever_(sh, row, d.m, 'Link curto', curto);
      v.curto = curto;
    } catch (e) {
      v.texto += ' · Não consegui criar o link curto agora (' + e.message + '); use o link de aprovação';
      anotarValidacao_(sh, row, d.m, v.texto);
    }
  } else {
    v.curto = d.linkCurto;
  }
  if (!d.ativo) escrever_(sh, row, d.m, 'Ativo', true);
  if (!d.status || statusEh_(d.status, 'ERRO') || statusEh_(d.status, 'ENCERRADO')) {
    escrever_(sh, row, d.m, 'Status', STATUS.AGUARDANDO);
  }
  CacheService.getScriptCache().remove('tok:' + token);
  try { atualizarListaProjetos_(); } catch (e) { /* aba Ver respostas ainda não criada */ }
  v.url = url;
  return v;
}

// ------------------------------------------------------------
//  MENSAGEM PARA O CLIENTE
// ------------------------------------------------------------

function resumoDasPecas_(est) {
  const partes = (est.pecas || []).map((p) => {
    const n = p.telas.length;
    if (p.tipo === 'stories') return 'Stories (' + n + (n === 1 ? ' tela)' : ' telas)');
    if (p.tipo === 'tiktok' && p.fotos) return 'TikTok (' + n + ' telas)';
    if (p.tipo === 'carrossel') return 'Carrossel (' + n + (n === 1 ? ' card)' : ' cards)');
    if (p.tipo === 'instazine') return 'Instazine (' + n + (n === 1 ? ' tela)' : ' telas)');
    return p.tipoNome;
  });
  if (partes.length <= 1) return partes.join('');
  return partes.slice(0, -1).join(', ') + ' e ' + partes[partes.length - 1];
}

function mensagemParaCliente_(d, est) {
  const prazo = fmtDataHora_(d.prazo);
  return 'Oi! Segue para aprovação o material da ação *' + (d.acao || d.cliente) + '*' + (d.versao ? ' (' + d.versao + ')' : '') + ': ' + resumoDasPecas_(est) + '.\n' +
    '👉 ' + (d.linkCurto || d.linkAprovacao) + '\n' +
    (prazo ? 'Preciso do OK até *' + prazo + '*. ' : '') +
    'É só abrir no celular, marcar cada tela e tocar em "Enviar resposta".\n' +
    '_Se aparecer "Não foi possível abrir o arquivo", abra o link numa janela anônima do navegador._';
}

// ------------------------------------------------------------
//  DATAS E UTILITÁRIOS
// ------------------------------------------------------------

function fusoHorario_() {
  try { return planilha_().getSpreadsheetTimeZone(); } catch (e) { return Session.getScriptTimeZone(); }
}

function paraData_(v) {
  if (v instanceof Date && !isNaN(v)) return v;
  if (typeof v === 'number' && v > 0) return new Date(v);
  return null;
}

/** "12/11 às 18h00" (ou o texto original, se a célula não for data). */
function fmtDataHora_(v) {
  const d = paraData_(v);
  if (!d) return String(v || '').trim();
  const temHora = d.getHours() || d.getMinutes();
  return Utilities.formatDate(d, fusoHorario_(), temHora ? "dd/MM 'às' HH'h'mm" : 'dd/MM/yyyy');
}

function fmtData_(v) {
  const d = paraData_(v);
  if (!d) return String(v || '').trim();
  return Utilities.formatDate(d, fusoHorario_(), 'dd/MM/yyyy');
}

function fmtCurto_(v) {
  const d = paraData_(v);
  return d ? Utilities.formatDate(d, fusoHorario_(), 'dd/MM HH:mm') : '';
}

function escHtml_(s) {
  return String(s == null ? '' : s).replace(/[&<>"']/g, (c) => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]));
}

/** Evita que um comentário que começa com "=" vire fórmula na planilha. */
function textoSeguro_(s) {
  const t = String(s || '');
  return /^[=+\-@]/.test(t) ? "'" + t : t;
}

// ------------------------------------------------------------
//  ESTADO (última avaliação de cada tela, por link)
// ------------------------------------------------------------

function abaEstado_() {
  const ss = planilha_();
  let sh = ss.getSheetByName(ABA_ESTADO);
  if (!sh) {
    sh = ss.insertSheet(ABA_ESTADO);
    sh.getRange(1, 1, 1, 3).setValues([['Token', 'Dados', 'Atualizado']]);
    sh.hideSheet();
  }
  return sh;
}

function lerEstado_(token) {
  const sh = abaEstado_();
  if (sh.getLastRow() < 2) return { items: {} };
  const f = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(token).matchEntireCell(true).findNext();
  if (!f) return { items: {} };
  try {
    const e = JSON.parse(sh.getRange(f.getRow(), 2).getValue());
    e.items = e.items || {};
    return e;
  } catch (err) {
    return { items: {} };
  }
}

function salvarEstado_(token, estado) {
  const sh = abaEstado_();
  const json = JSON.stringify(estado);
  if (sh.getLastRow() >= 2) {
    const f = sh.getRange(2, 1, sh.getLastRow() - 1, 1).createTextFinder(token).matchEntireCell(true).findNext();
    if (f) {
      sh.getRange(f.getRow(), 2, 1, 2).setValues([[json, new Date()]]);
      return;
    }
  }
  sh.appendRow([token, json, new Date()]);
}

// ------------------------------------------------------------
//  AUTOMAÇÕES (gatilhos)
// ------------------------------------------------------------

/**
 * Gatilho simples (não precisa instalar): marcar/desmarcar "Ativo".
 * Desmarcado = link encerrado. Marcado de novo = volta o status anterior.
 */
function onEdit(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() === ABA_VER && e.range.getA1Notation() === 'B3') { mostrarRespostas_(String(e.range.getValue() || '')); return; }
    if (sh.getName() !== ABA_PROJETOS || e.range.getRow() < 2) return;
    const m = mapaColunas_(sh);
    // Escolheu a Revista: preenche o Perfil Instagram com o @ da revista (se estiver vazio ou com @ de outra revista)
    // Escolheu o Responsável: preenche o e-mail com o da aba "Equipe"
    if (e.range.getColumn() === m['Responsável'] && m['E-mail do responsável']) {
      for (let row = e.range.getRow(); row < e.range.getRow() + e.range.getNumRows(); row++) preencherEmail_(sh, row, m);
      return;
    }
    if (e.range.getColumn() === m['Revista'] && m['Perfil Instagram']) {
      for (let row = e.range.getRow(); row < e.range.getRow() + e.range.getNumRows(); row++) preencherPerfil_(sh, row, m);
      return;
    }
    if (e.range.getColumn() !== m['Ativo'] || e.range.getNumRows() !== 1) return;
    const row = e.range.getRow();
    const celStatus = sh.getRange(row, m['Status']);
    const token = sh.getRange(row, m['Token']).getValue();
    if (!token) return;
    if (e.range.getValue() === true) {
      if (statusEh_(celStatus.getValue(), 'ENCERRADO')) {
        celStatus.setValue(celStatus.getNote().replace(/^Antes: /, '') || STATUS.AGUARDANDO);
        celStatus.setNote('');
      }
    } else if (!statusEh_(celStatus.getValue(), 'ENCERRADO')) {
      celStatus.setNote('Antes: ' + celStatus.getValue());
      celStatus.setValue(STATUS.ENCERRADO);
    }
    CacheService.getScriptCache().remove('tok:' + token);
  } catch (err) {
    console.error(err);
  }
}

/** Gatilho instalável: gera o link sozinho quando alguém cola o "Link da pasta". */
function aoEditarAutomatico(e) {
  try {
    const sh = e.range.getSheet();
    if (sh.getName() !== ABA_PROJETOS || e.range.getRow() < 2 || e.range.getNumRows() !== 1) return;
    const m = mapaColunas_(sh);
    if (e.range.getColumn() !== m['Link da pasta']) return;
    if (!String(e.range.getValue() || '').trim()) return;
    try {
      gerarLink_(sh, e.range.getRow());
    } catch (err) {
      anotarValidacao_(sh, e.range.getRow(), m, '❌ ' + err.message);
    }
  } catch (err) {
    console.error(err);
  }
}

/** Gatilho de hora em hora: confere se algo mudou no Drive depois da resposta do cliente. */
function verificarAlteracoesAgendado() {
  atualizarSozinho_();
  verificarAlteracoes_();
}

function verificarAlteracoes_() {
  const inicio = Date.now();
  const sh = abaProjetos_();
  const ultima = sh.getLastRow();
  let mudaram = 0;
  for (let row = 2; row <= ultima; row++) {
    if (Date.now() - inicio > 4.5 * 60 * 1000) break; // limite de tempo do Apps Script
    const d = lerLinha_(sh, row);
    if (!d.token || !d.ativo || !d.pastaId) continue;
    if (statusEh_(d.status, 'ALTERADO') || statusEh_(d.status, 'ENCERRADO')) continue;
    const estado = lerEstado_(d.token);
    if (!estado.respondidoEm) continue;
    try {
      const est = montarEstrutura_(d.pastaId, { semCache: true });
      if (est.fatal) continue;
      if (detectarAlteracoes_(d, est, estado)) mudaram++;
    } catch (err) {
      console.error('Linha ' + row + ': ' + err);
    }
  }
  return mudaram;
}

function ativarAutomacoes() {
  comAviso_(() => {
    const ss = planilha_();
    PropertiesService.getScriptProperties().setProperty('PLANILHA_ID', ss.getId());
    ScriptApp.getProjectTriggers().forEach((t) => {
      if (['aoEditarAutomatico', 'verificarAlteracoesAgendado'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
    });
    ScriptApp.newTrigger('aoEditarAutomatico').forSpreadsheet(ss).onEdit().create();
    ScriptApp.newTrigger('verificarAlteracoesAgendado').timeBased().everyHours(1).create();
    SpreadsheetApp.getUi().alert('Automações ativadas',
      '• Ao colar um link na coluna "Link da pasta", o link de aprovação é gerado sozinho.\n' +
      '• De hora em hora, o sistema confere se alguma imagem ou texto mudou depois da resposta do cliente.',
      SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

// ------------------------------------------------------------
//  CONFIGURAÇÃO INICIAL
// ------------------------------------------------------------

function configurarUrlWebApp() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const r = ui.prompt('Endereço do Web App',
      'Cole o "URL do app da Web" que aparece depois de Implantar (termina em /exec):',
      ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    const url = r.getResponseText().trim();
    if (!/^https:\/\/script\.google\.com\/.+\/exec$/.test(url)) {
      throw new Error('Este endereço não parece o de um Web App. Ele começa com https://script.google.com/ e termina com /exec.');
    }
    PropertiesService.getScriptProperties().setProperty('WEBAPP_URL', url);
    // Atualiza os links que já existem
    const sh = abaProjetos_();
    const m = mapaColunas_(sh);
    let n = 0;
    for (let row = 2; row <= sh.getLastRow(); row++) {
      const token = String(sh.getRange(row, m['Token']).getValue() || '').trim();
      if (token) {
        sh.getRange(row, m['Link de aprovação']).setValue(url + '?p=' + token); n++;
        if (m['Link curto']) sh.getRange(row, m['Link curto']).setValue(''); // o link curto antigo apontava para o endereço velho
      }
    }
    ui.alert('Endereço salvo', n ? n + ' link(s) de aprovação foram atualizados.' : 'Pronto. Agora é só gerar os links.', ui.ButtonSet.OK);
  });
}

/** Texto pequeno que aparece no topo da página do cliente. */
function textoTopo_() {
  return PropertiesService.getScriptProperties().getProperty('TEXTO_TOPO') || 'Aprovação de conteúdos Condé Nast';
}

/** Endereço da página externa no GitHub (ex.: https://fulana.github.io/aprovacoes/). */
function configurarPaginaExterna() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const atual = PropertiesService.getScriptProperties().getProperty('PAGINA_EXTERNA') || '(nenhuma)';
    const r = ui.prompt('Página externa (GitHub)',
      'Cole o endereço da página publicada no GitHub, ex.: https://fulana.github.io/aprovacoes/\n' +
      'Deixe em branco para voltar a usar o link direto do Google.\n\nAtual: ' + atual, ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK) return;
    let url = r.getResponseText().trim();
    if (!url) {
      PropertiesService.getScriptProperties().deleteProperty('PAGINA_EXTERNA');
      ui.alert('Pronto', 'Os próximos links voltam a abrir direto no Google.', ui.ButtonSet.OK);
      return;
    }
    url = url.replace(/[?#].*$/, '').replace(/index\.html$/i, '');
    if (!/\/$/.test(url)) url += '/';
    if (!/^https:\/\/[a-z0-9-]+\.github\.io\/[\w.\-\/]*$/i.test(url)) {
      throw new Error('O endereço precisa ser do GitHub Pages, no formato https://usuario.github.io/aprovacoes/');
    }
    PropertiesService.getScriptProperties().setProperty('PAGINA_EXTERNA', url);
    ui.alert('Pronto',
      'Página externa configurada: ' + url + '\n\n' +
      'Os links novos já saem por ela. Para trocar o link de um projeto em andamento, clique na linha e use ' +
      'Aprovações → Gerar link desta linha (o link curto é refeito; o link antigo continua funcionando).',
      ui.ButtonSet.OK);
  });
}

function configurarTextoTopo() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const r = ui.prompt('Texto do topo da página',
      'Hoje está: "' + textoTopo_() + '"\n\nDigite o novo texto (ex.: na cópia do Marcelo, "Aprovação de conteúdos Marcelo Calenda"):',
      ui.ButtonSet.OK_CANCEL);
    if (r.getSelectedButton() !== ui.Button.OK || !r.getResponseText().trim()) return;
    PropertiesService.getScriptProperties().setProperty('TEXTO_TOPO', r.getResponseText().trim().slice(0, 80));
    ui.alert('Texto salvo', 'A página do cliente passa a mostrar: "' + textoTopo_() + '"', ui.ButtonSet.OK);
  });
}

/** Cria as abas, cabeçalhos, formatação e o guia "Como usar". Pode rodar de novo sem perder dados. */
function prepararPlanilha() {
  comAviso_(() => {
    const ss = planilha_();
    PropertiesService.getScriptProperties().setProperty('PLANILHA_ID', ss.getId());

    // Cada passo roda separado: se um falhar, os outros continuam e a mensagem final avisa
    const falhas = [];
    const passo = (nome, fn) => { try { fn(); SpreadsheetApp.flush(); } catch (e) { falhas.push(nome + ' (' + e.message + ')'); } };

    // --- Projetos ---
    let sh = ss.getSheetByName(ABA_PROJETOS) || ss.insertSheet(ABA_PROJETOS, 0);
    // Colunas retiradas: "Versão", "O que mudou nesta versão" e "Validação" (o resultado da leitura da pasta virou nota no Status)
    passo('retirar colunas Versão, O que mudou e Validação', () => {
      [[sh, ['O que mudou nesta versão', 'Versão', 'Validação']], [ss.getSheetByName(ABA_RESPOSTAS), ['Versão']]].forEach(([aba, nomes]) => {
        if (!aba) return;
        nomes.forEach((nome) => { const mm = mapaColunas_(aba); if (mm[nome]) aba.deleteColumn(mm[nome]); });
      });
    });
    garantirCabecalhos_(sh, COLUNAS_PROJETOS);
    let naoMovidas = [];
    try { naoMovidas = ordenarColunas_(sh, COLUNAS_PROJETOS); } catch (e) { naoMovidas = ['(todas)']; }
    PropertiesService.getScriptProperties().setProperty('COLUNAS_NAO_MOVIDAS', naoMovidas.join(', '));
    passo('preencher Perfil Instagram', () => preencherPerfisEmBloco_(sh));
    const m = mapaColunas_(sh);
    const linhas = Math.max(sh.getMaxRows(), 500);
    if (sh.getMaxRows() < linhas) sh.insertRowsAfter(sh.getMaxRows(), linhas - sh.getMaxRows());
    passo('formatar a aba Projetos', () => {
    estilizarCabecalho_(sh);
    const larguras = {
      'Cliente': 120, 'Ação': 170, 'Perfil Instagram': 130, 'Collab': 70, 'Revista': 110, 'Responsável': 120, 'E-mail do responsável': 190,
      'Veiculação': 100, 'Prazo de aprovação': 140, 'Link da pasta': 220, 'Link de aprovação': 240, 'Link curto': 230, 'Status': 190,
      'Última resposta': 230, 'Ativo': 60, 'Token': 80,
    };
    Object.keys(larguras).forEach((k) => { if (m[k]) sh.setColumnWidth(m[k], larguras[k]); });
    const corpo = (nome) => sh.getRange(2, m[nome], linhas - 1, 1);
    corpo('Ativo').insertCheckboxes();
    corpo('Collab').insertCheckboxes();
    sh.getRange(1, m['Collab']).setNote('Marque quando o post for collab: o mockup mostra "@revista e @marca" (o @ da marca vem da coluna "Cliente").');
    corpo('Revista').setDataValidation(SpreadsheetApp.newDataValidation()
      .requireValueInList(['Vogue', 'Vogue Noiva', 'Vogue e Vogue Noiva', 'Vogue e GQ', 'Vogue, GQ e Glamour', 'GQ', 'Glamour', 'Casa Vogue'], true).setAllowInvalid(true).build());
    corpo('Veiculação').setNumberFormat('dd/mm/yyyy');
    corpo('Prazo de aprovação').setNumberFormat('dd/mm/yyyy hh:mm');
    corpo('Última resposta').setWrap(true);
    sh.hideColumns(m['Token']);
    // Formatação condicional por status
    const faixa = corpo('Status');
    const regras = sh.getConditionalFormatRules().filter((r) => r.getRanges().every((g) => g.getColumn() !== m['Status']));
    Object.keys(CORES_STATUS).forEach((k) => {
      regras.push(SpreadsheetApp.newConditionalFormatRule()
        .whenTextContains(textoStatus_(k))
        .setBackground(CORES_STATUS[k][0]).setFontColor(CORES_STATUS[k][1])
        .setRanges([faixa]).build());
    });
    sh.setConditionalFormatRules(regras);
    // Colunas preenchidas pelo script com fundo levemente diferente
    ['Link de aprovação', 'Link curto', 'Status', 'Última resposta'].forEach((k) => { if (m[k]) sh.getRange(1, m[k]).setBackground('#3A3A3A'); });
    sh.getRange(1, m['Link de aprovação']).setNote('Preenchido pelo script');
    if (m['Perfil Instagram']) sh.getRange(1, m['Perfil Instagram']).setNote('Opcional. Vazio = @ da revista (Vogue → @voguebrasil, Vogue Noiva → @voguenoiva, GQ → @gqbrasil, Glamour → @glamourbrasil, Casa Vogue → @casavoguebrasil). Preencha só se o post sair em outro perfil.');
    });

    // --- Respostas ---
    passo('aba Respostas', () => {
    const shR = ss.getSheetByName(ABA_RESPOSTAS) || ss.insertSheet(ABA_RESPOSTAS);
    garantirCabecalhos_(shR, COLUNAS_RESPOSTAS);
    estilizarCabecalho_(shR);
    const mR = mapaColunas_(shR);
    shR.getRange(2, mR['Data/hora'], shR.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    shR.getRange(2, mR['Arquivo modificado em'], shR.getMaxRows() - 1, 1).setNumberFormat('dd/mm/yyyy hh:mm');
    shR.setColumnWidth(mR['Comentário'], 320);
    if (mR['Trecho comentado']) { shR.setColumnWidth(mR['Trecho comentado'], 260); shR.getRange(2, mR['Trecho comentado'], shR.getMaxRows() - 1, 1).setWrap(true); }
    shR.getRange(2, mR['Comentário'], shR.getMaxRows() - 1, 1).setWrap(true);
    shR.hideColumns(mR['Chave'], 2);
    if (shR.isSheetHidden()) shR.showSheet();
    });

    // --- Estado (oculta) ---
    passo('aba Equipe', () => {
      const eq = prepararAbaEquipe_(ss);
      const mm = mapaColunas_(sh);
      if (mm['Responsável']) {
        sh.getRange(2, mm['Responsável'], sh.getMaxRows() - 1, 1).setDataValidation(SpreadsheetApp.newDataValidation()
          .requireValueInRange(eq.getRange('A2:A200'), true).setAllowInvalid(true).build());
      }
      preencherEmailsEmBloco_(sh);
    });

    passo('aba _Estado', () => {
    abaEstado_();
    });

    // --- Ver respostas ---
    // A aba "Ver respostas" saiu do sistema: apaga se existir
    passo('apagar aba Ver respostas', () => {
    const ver = ss.getSheetByName(ABA_VER);
    if (ver) ss.deleteSheet(ver);
    });

    // --- Como usar ---
    passo('aba Como usar', () => {
    montarAbaComoUsar_(ss);
    });

    // Remove a aba vazia padrão ("Página1"/"Sheet1"), se existir
    passo('limpar abas vazias', () => {
    ss.getSheets().forEach((s) => {
      if ([ABA_PROJETOS, ABA_RESPOSTAS, ABA_COMO_USAR, ABA_ESTADO, ABA_EQUIPE, ABA_VER, ABA_ARQ_PROJ, ABA_ARQ_RESP].indexOf(s.getName()) < 0 && s.getLastRow() === 0 && ss.getSheets().length > 1) {
        ss.deleteSheet(s);
      }
    });
    });
    ss.setActiveSheet(sh);
    SpreadsheetApp.getUi().alert('Planilha pronta',
      'Abas criadas: Projetos, Respostas e Como usar.' +
      (PropertiesService.getScriptProperties().getProperty('COLUNAS_NAO_MOVIDAS')
        ? '\n\nNão consegui mudar de lugar estas colunas: ' + PropertiesService.getScriptProperties().getProperty('COLUNAS_NAO_MOVIDAS') + '. Se quiser, arraste-as com o mouse (clique na letra da coluna e arraste). O sistema funciona com as colunas em qualquer ordem.'
        : '') +
      (falhas.length ? '\n\nAlguns passos não funcionaram: ' + falhas.join(' · ') : ''),
      SpreadsheetApp.getUi().ButtonSet.OK);
  });
}

/** Troca o nome de uma coluna antiga (mantém os dados). */
function renomearCabecalho_(sh, antigo, novo) {
  const m = mapaColunas_(sh);
  if (!sh.getLastColumn()) return;
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map((v) => String(v).trim());
  const i = cab.indexOf(antigo);
  if (i >= 0 && cab.indexOf(novo) < 0) sh.getRange(1, i + 1).setValue(novo);
}

/** Coloca as colunas na ordem padrão (colunas extras do time ficam no fim). */
function ordenarColunas_(sh, ordem) {
  let pos = 1;
  const falhas = [];
  ordem.forEach((nome) => {
    const m = mapaColunas_(sh);
    const col = m[nome];
    if (!col) return;
    if (col !== pos) {
      try {
        const letra = colunaLetra_(col);
        sh.moveColumns(sh.getRange(letra + ':' + letra), pos);
        SpreadsheetApp.flush();
      } catch (e) {
        falhas.push(nome);
        return; // deixa onde está e segue com as outras
      }
    }
    pos++;
  });
  return falhas;
}

function colunaLetra_(n) {
  let s = '';
  while (n > 0) { const r = (n - 1) % 26; s = String.fromCharCode(65 + r) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

function garantirCabecalhos_(sh, colunas) {
  const atuais = sh.getLastColumn() ? sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0].map(String) : [];
  if (!atuais.some(Boolean)) {
    sh.getRange(1, 1, 1, colunas.length).setValues([colunas]);
    return;
  }
  colunas.forEach((c) => {
    if (atuais.indexOf(c) < 0) {
      const col = sh.getLastColumn() + 1;
      if (col > sh.getMaxColumns()) sh.insertColumnAfter(sh.getMaxColumns());
      sh.getRange(1, col).setValue(c);
      atuais.push(c);
    }
  });
}

function estilizarCabecalho_(sh) {
  const cab = sh.getRange(1, 1, 1, sh.getLastColumn());
  cab.setFontWeight('bold').setBackground('#111111').setFontColor('#FFFFFF').setVerticalAlignment('middle').setWrap(true);
  sh.setRowHeight(1, 38);
  sh.setFrozenRows(1);
}

function montarAbaComoUsar_(ss) {
  let sh = ss.getSheetByName(ABA_COMO_USAR);
  if (sh) sh.clear(); else sh = ss.insertSheet(ABA_COMO_USAR);
  const L = [
    ['Como usar o sistema de aprovação', 'titulo'],
    ['O time continua trabalhando no Drive. O cliente recebe um link com as peças montadas como no Instagram (e a matéria como no site) e aprova tela por tela pelo celular, sem login.', 'texto'],
    ['', ''],
    ['Passo a passo', 'secao'],
    ['1. Organize a pasta do projeto no Drive (modelo abaixo).', 'texto'],
    ['2. Na aba "Projetos", preencha uma linha (o Responsável é escolhido na lista e o e-mail aparece sozinho; para incluir alguém no time, use a aba "Equipe". Para mandar cópia das respostas para outras pessoas, escreva os e-mails delas depois do e-mail do responsável, separados por vírgula): Cliente (escreva o @ do Instagram da marca, ex.: @sculptrabrasil — ele aparece em "Parceria paga com" no feed, carrossel, stories e reels), Ação, Revista, Collab (marque se o post for collab), Responsável, e-mail, prazo e versão. "Perfil Instagram" é opcional: vazio, o sistema usa o @ da revista (ex.: @voguebrasil). Cole o link da pasta em "Link da pasta".', 'texto'],
    ['3. O link de aprovação aparece sozinho em alguns segundos. Se não aparecer: clique na linha e use Aprovações → Gerar link desta linha.', 'texto'],
    ['4. Confira o resultado: ao gerar o link aparece uma janela ("OK – 3 peças, 14 telas" = tudo certo; se tiver aviso, ele diz o que corrigir). O mesmo texto fica guardado na célula de Status (passe o mouse). Depois use Aprovações → Abrir prévia.', 'texto'],
    ['5. Use Aprovações → Copiar mensagem para o cliente e envie pelo WhatsApp ou e-mail. A mensagem já usa o "Link curto" (ex.: tinyurl.com/vogue-huawei-v1), que leva para a mesma página do "Link de aprovação".', 'texto'],
    ['6. Acompanhe a coluna "Status". A resposta chega no seu e-mail. Para ver o detalhe tela por tela de um projeto: clique na linha dele e use Aprovações → Ver respostas desta linha (a aba Respostas abre filtrada). Para voltar a ver tudo: Aprovações → Mostrar todas as respostas.', 'texto'],
    ['7. Projeto concluído: desmarque "Ativo" (o link deixa de funcionar). Uma vez por mês, use Aprovações → Arquivar projetos encerrados.', 'texto'],
    ['', ''],
    ['Modelo de pasta no Drive', 'secao'],
    ['📁 Huawei – FreeBuds  (pasta do projeto)', 'mono'],
    ['     📁 Feed          → post.jpg  (com 2 ou mais imagens vira carrossel sozinho)', 'mono'],
    ['     📁 Instazine     → Tela 1.jpg, Tela 2.jpg… (carrossel 4:5 no formato instazine; aceita vídeo no meio)', 'mono'],
    ['     📁 Carrossel     → card 1.jpg, card 2.jpg…  (artes finais, com texto aplicado)', 'mono'],
    ['     📁 Stories       → abertura.jpg, tela 1.jpg, tela 2.jpg…', 'mono'],
    ['     📁 Reels         → capa.jpg + o vídeo', 'mono'],
    ['     📁 TikTok        → capa.jpg + o vídeo (vários vídeos = vários posts)', 'mono'],
    ['     📁 YouTube       → thumb.jpg + o vídeo completo em alta', 'mono'],
    ['     📁 Site          → capa.jpg, imagem 1.jpg… + Google Doc da matéria', 'mono'],
    ['     📄 Textos        → Google Doc com os textos (ou um doc dentro de cada subpasta)', 'mono'],
    ['     🖼 logo.png      → opcional, aparece no topo da página', 'mono'],
    ['• Não precisa numerar as subpastas: a página sempre mostra Feed → Carrossel → Stories → Reels → TikTok → YouTube → Site.', 'texto'],
    ['• Projeto com posts SEPARADOS em várias revistas (ex.: feed e stories da Vogue, da GQ e da Glamour): crie uma pasta por revista e, dentro de cada uma, as pastas de sempre. Uma linha só na planilha, com o link da pasta do projeto:', 'texto'],
    ['     📁 Vogue   → 📁 Feed, 📁 Stories', 'mono'],
    ['     📁 GQ      → 📁 Feed, 📁 Stories', 'mono'],
    ['     📁 Glamour → 📁 Feed, 📁 Stories', 'mono'],
    ['  Cada peça sai com o perfil, o logo e a fonte dos stories da sua revista ("Feed · Vogue", "Feed · GQ"…). Na coluna Revista, pode marcar "Vogue, GQ e Glamour". (Isso é diferente de post CONJUNTO, publicado pelas três revistas juntas: aí não precisa separar pastas.)', 'texto'],
    ['• Reels e YouTube: o vídeo fica na própria subpasta. Ao gerar o link, o sistema tenta liberar o vídeo para "Qualquer pessoa com o link" (Leitor); se não tiver permissão, o aviso aparece ao gerar o link (e fica na nota do Status) e alguém libera no Drive.', 'texto'],
    ['• O tipo vem do nome da subpasta: Feed/Post, Carrossel/Carousel, Stories/Story, Reels/Vídeo, Site/Matéria. Outras subpastas são ignoradas (aparece um aviso).', 'texto'],
    ['• Stories: a capa padrão (tela preta com logos) precisa ter "abertura" no nome. Ela sempre aparece em primeiro, não pede aprovação e mostra o aviso de que não pode ser modificada.', 'texto'],
    ['• As imagens seguem a ordem do nome (tela 2 antes de tela 10). Aceita JPG, PNG, WEBP e HEIC (confira HEIC na prévia).', 'texto'],
    ['• As subpastas "Fotos enviadas pelo cliente" e "Ajustes" são criadas sozinhas (fotos do cliente e doc com os ajustes). Não mexa nelas.', 'texto'],
    ['', ''],
    ['Textos (Google Doc ou Word)', 'secao'],
    ['O texto pode ficar num doc "Textos" na pasta principal ou num doc dentro de cada subpasta (o de dentro da subpasta tem prioridade).', 'texto'],
    ['#tela 01', 'mono'],
    ['Texto da tela 1 (aparece por cima da imagem no mockup)', 'mono'],
    ['#tela 02', 'mono'],
    ['Texto da tela 2', 'mono'],
    ['@perfil', 'mono'],
    ['Link do site', 'mono'],
    ['Texto: Conheça todos os detalhes   (vira o sticker de link da tela)', 'mono'],
    ['', 'mono'],
    ['Feed', 'mono'],
    ['Legenda do post, com #hashtags e @marcações (pode ter várias linhas)', 'mono'],
    ['', 'mono'],
    ['Reels', 'mono'],
    ['Legenda: …', 'mono'],
    ['(o vídeo vai na pasta Reels: o cliente toca na capa e ele abre no Google Drive)', 'mono'],
    ['', 'mono'],
    ['YouTube', 'mono'],
    ['Título: título do vídeo', 'mono'],
    ['Descrição: texto da descrição (pode ter várias linhas)', 'mono'],
    ['• Funciona com "tela 1", "Tela 01:", "#tela 01", "TELA 1 -", "Story 1", "Tela 1 de 5". Negrito e listas não atrapalham.', 'texto'],
    ['• "Feed", "Stories", "Carrossel" ou "Reels" sozinhos numa linha marcam o começo de cada peça (ou "Peça 1 – Stories").', 'texto'],
    ['', ''],
    ['Matéria de site (Google Doc dentro da pasta Site)', 'secao'],
    ['Título: …', 'mono'],
    ['Linha fina: …', 'mono'],
    ['Autor: nome (opcional)', 'mono'],
    ['Legenda da capa: texto — Foto: crédito', 'mono'],
    ['Texto:', 'mono'],
    ['Primeiro parágrafo…', 'mono'],
    ['Imagem 1: legenda — Foto: crédito   (a imagem entra neste ponto)', 'mono'],
    ['Intertítulo: … (opcional)', 'mono'],
    ['Segundo parágrafo…', 'mono'],
    ['• A capa é a imagem com "capa" no nome (ou a primeira). "Imagem 1" é o arquivo "imagem 1.jpg".', 'texto'],
    ['• O cabeçalho do mockup mostra a revista (Vogue, Vogue Noiva, GQ, Glamour, Casa Vogue, ou os posts conjuntos "Vogue e Vogue Noiva", "Vogue e GQ" e "Vogue, GQ e Glamour") da coluna "Revista" (ou do Perfil Instagram).', 'texto'],
    ['• Quando o texto vem de um Google Doc, a página mostra o bloco "Abrir o documento para editar" (no começo e no fim da matéria). O cliente muda o texto direto no Docs, no modo sugestão; não há comentário por trechos na página. Ao gerar o link, o sistema libera esse doc como Comentarista para quem tem o link.', 'texto'],
    ['', ''],
    ['O que o cliente pode fazer', 'secao'],
    ['• Marcar ✅ Aprovado ou ✏️ Ajustar em cada tela, card, post ou na matéria. Pode enviar tudo de uma vez ou só uma parte (e voltar depois pelo mesmo link para o resto).', 'texto'],
    ['• No ✏️ Ajustar: comentar um trecho do texto (toca na frase; o trecho fica grifado), escrever um comentário geral (até 700 caracteres) e enviar fotos para substituir.', 'texto'],
    ['• Se o cliente reescrever o texto inteiro no comentário, a página avisa para ele apontar o que mudar.', 'texto'],
    ['• Versão para imprimir / PDF no topo da página.', 'texto'],
    ['', ''],
    ['Onde ficam as respostas', 'secao'],
    ['• Aba "Projetos": uma linha por projeto, com Status e Última resposta. É o painel do dia a dia.', 'texto'],
    ['• Aba "Respostas": uma linha por tela avaliada, com as mais novas no topo. Use Aprovações → Ver respostas desta linha para ver só um projeto.', 'texto'],
    ['• Abas "Arquivo – Projetos" e "Arquivo – Respostas": projetos encerrados, depois de usar Arquivar.', 'texto'],
    ['• Fotos do cliente: no Drive, pasta do projeto → "Fotos enviadas pelo cliente".', 'texto'],
    ['• Doc com os ajustes: no Drive, pasta do projeto → "Ajustes". Cada resposta nova entra no topo, organizada por peça. O link também vem no e-mail e na coluna "Última resposta".', 'texto'],
    ['', ''],
    ['Arquivar projetos (limpeza da planilha)', 'secao'],
    ['1. Quando um projeto terminar, desmarque a caixa "Ativo" na linha dele. O status vira "Encerrado" e o link do cliente para de funcionar.', 'texto'],
    ['2. De vez em quando (ex.: uma vez por mês), use Aprovações → Arquivar projetos encerrados e confirme.', 'texto'],
    ['3. Os projetos com "Ativo" desmarcado e as respostas deles vão para as abas "Arquivo – Projetos" e "Arquivo – Respostas". Nada é apagado.', 'texto'],
    ['• O arquivamento é sempre manual e não tem prazo: projetos com "Ativo" marcado nunca são arquivados, mesmo que durem meses.', 'texto'],
    ['• Desmarcou "Ativo" sem querer? Marque de novo (antes de arquivar) e o link volta a funcionar com o status anterior.', 'texto'],
    ['', ''],
    ['O que cada status quer dizer', 'secao'],
    [STATUS.AGUARDANDO + ' — link gerado, o cliente ainda não abriu.', 'texto'],
    [STATUS.VISUALIZADO + ' — o cliente abriu a página (com data e hora).', 'texto'],
    [STATUS.APROVADO + ' — todas as telas aprovadas.', 'texto'],
    [STATUS.AJUSTES + ' — o cliente pediu ajuste em pelo menos uma tela.', 'texto'],
    [STATUS.PARCIAL + ' — resposta incompleta.', 'texto'],
    [STATUS.ALTERADO + ' — alguma imagem ou texto mudou no Drive depois da resposta. Avise o cliente: as telas alteradas aparecem com o selo "Alterado em…".', 'texto'],
    [STATUS.ENCERRADO + ' — "Ativo" desmarcado; o link não funciona mais.', 'texto'],
    [STATUS.ERRO + ' — a pasta não pôde ser lida. Passe o mouse na célula de Status para saber o motivo.', 'texto'],
    ['', ''],
    ['Dicas', 'secao'],
    ['• Trocou uma imagem ou corrigiu um texto? Não precisa gerar link novo: quem abrir o link vê a versão nova em até 3 minutos.', 'texto'],
    ['• Rodada nova com mudanças: é só trocar os arquivos e textos no Drive. O cliente vê as telas alteradas com o selo "Alterado em…" e avalia de novo.', 'texto'],
    ['• Para testar sem bagunçar: use Abrir prévia (não grava nada). Se fez um teste no link de verdade, use Aprovações → Limpar respostas desta linha.', 'texto'],
    ['• O cliente nunca vê o Drive. As pastas continuam privadas; só o sistema lê.', 'texto'],
  ];
  sh.getRange(1, 1, L.length, 1).setValues(L.map((l) => [l[0]]));
  sh.setColumnWidth(1, 900);
  sh.getRange(1, 1, L.length, 1).setWrap(true).setVerticalAlignment('middle').setFontFamily('Arial').setFontSize(11);
  L.forEach((l, i) => {
    const c = sh.getRange(i + 1, 1);
    if (l[1] === 'titulo') c.setFontSize(18).setFontWeight('bold');
    if (l[1] === 'secao') c.setFontSize(13).setFontWeight('bold').setBackground('#111111').setFontColor('#FFFFFF');
    if (l[1] === 'mono') c.setFontFamily('Roboto Mono').setBackground('#F5F3EF').setWrap(false);
  });
  sh.setRowHeight(1, 40);
  sh.setHiddenGridlines(true);
  sh.setFrozenRows(0);
}

/**
 * ============================================================
 *  Arquivo: Estrutura.gs
 *  Lê a pasta do Drive (subpastas = peças, imagens = telas),
 *  interpreta o doc "Textos" e monta a estrutura do projeto.
 *  Também gera os avisos da leitura da pasta (nota na célula de Status).
 * ============================================================
 */

// Vídeos até este tamanho, dentro de carrossel e TikTok em telas, rodam sozinhos na página (sem clicar)
const LIMITE_VIDEO_LEVE = 50 * 1024 * 1024;

const TIPOS = {
  stories: { nome: 'Stories', unidade: 'Tela', plural: 'telas' },
  carrossel: { nome: 'Carrossel', unidade: 'Card', plural: 'cards' },
  instazine: { nome: 'Instazine', unidade: 'Tela', plural: 'telas' },
  feed: { nome: 'Feed', unidade: 'Post', plural: 'posts' },
  reels: { nome: 'Reels', unidade: 'Reels', plural: 'reels' },
  tiktok: { nome: 'TikTok', unidade: 'TikTok', plural: 'tiktoks' },
  youtube: { nome: 'YouTube', unidade: 'Vídeo', plural: 'vídeos' },
  site: { nome: 'Site', unidade: 'Bloco', plural: 'blocos' },
};

const CACHE_ESTRUTURA_SEG = 180; // a página reflete mudanças do Drive em até 3 minutos

/** Minúsculas e sem acentos, para comparar nomes. */
function semAcento_(s) {
  return String(s || '').normalize('NFD').replace(/[\u0300-\u036f]/g, '').toLowerCase();
}

/** Reconhece o tipo da peça pelo nome da subpasta ou do título no doc. */
function detectarTipo_(nome) {
  const n = semAcento_(nome);
  if (/tik\s*tok/.test(n)) return 'tiktok';
  if (/youtube|\byt\b/.test(n)) return 'youtube';
  if (/insta\s*-?\s*zine/.test(n)) return 'instazine';
  if (/carross?e?l|carousel/.test(n)) return 'carrossel';
  if (/stor(y|ies|ie)\b|stories|story/.test(n)) return 'stories';
  if (/\breels?\b|\bvideo\b/.test(n)) return 'reels';
  if (/\bfeed\b|\bpost\b/.test(n)) return 'feed';
  if (/\bsite\b|materia|artigo/.test(n)) return 'site';
  return null;
}

/** Feed, carrossel e instazine são o mesmo tipo de post: o texto de um vale para o outro. */
function tiposCombinam_(a, b) {
  if (a === b) return true;
  const post = ['feed', 'carrossel', 'instazine'];
  return post.indexOf(a) >= 0 && post.indexOf(b) >= 0;
}

/** Ordem natural: "tela 2" vem antes de "tela 10". */
function compararNatural_(a, b) {
  const pa = semAcento_(a).replace(/\s+/g, '').match(/\d+|\D+/g) || [];
  const pb = semAcento_(b).replace(/\s+/g, '').match(/\d+|\D+/g) || [];
  for (let i = 0; i < Math.min(pa.length, pb.length); i++) {
    const x = pa[i], y = pb[i];
    if (x === y) continue;
    const nx = /^\d/.test(x), ny = /^\d/.test(y);
    if (nx && ny) {
      const d = parseInt(x, 10) - parseInt(y, 10);
      if (d) return d;
      return x.length - y.length;
    }
    return x < y ? -1 : 1;
  }
  return pa.length - pb.length;
}

/** Tela de abertura dos stories: nome com "abertura" (ou "tela 0"). */
function ehAbertura_(nome) {
  const n = semAcento_(nome);
  return /abertura/.test(n) || /^tela\s*0+\D/.test(n);
}

function ehImagem_(mime, nome) {
  return /^image\/(jpeg|jpg|png|webp|heic|heif)$/i.test(mime) || /\.(jpe?g|png|webp|heic|heif)$/i.test(nome);
}

function hashCurto_(s) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, String(s), Utilities.Charset.UTF_8);
  return Utilities.base64EncodeWebSafe(bytes).slice(0, 16);
}

// ------------------------------------------------------------
//  CACHE PARA TEXTOS GRANDES (divide em pedaços de até ~45 mil caracteres)
// ------------------------------------------------------------

function cacheGravarGrande_(chave, texto, segundos) {
  const T = 45000;
  const n = Math.ceil(texto.length / T);
  if (!n || n > 20) return;
  const obj = {};
  for (let i = 0; i < n; i++) obj[chave + ':' + i] = texto.substr(i * T, T);
  obj[chave] = String(n);
  try { CacheService.getScriptCache().putAll(obj, segundos); } catch (e) { /* cache cheio: segue sem */ }
}

function cacheLerGrande_(chave) {
  const c = CacheService.getScriptCache();
  const n = parseInt(c.get(chave) || '0', 10);
  if (!n) return null;
  const chaves = [];
  for (let i = 0; i < n; i++) chaves.push(chave + ':' + i);
  const got = c.getAll(chaves);
  let s = '';
  for (let i = 0; i < chaves.length; i++) {
    if (got[chaves[i]] == null) return null;
    s += got[chaves[i]];
  }
  return s;
}

// ------------------------------------------------------------
//  ESTRUTURA DO PROJETO
// ------------------------------------------------------------

/**
 * Devolve a estrutura do projeto (usa cache curto).
 * { atualizado, logo, pecas[], imagens[], avisos[], fatal, totais }
 */
function montarEstrutura_(pastaId, op) {
  op = op || {};
  const chave = 'est6:' + pastaId;
  if (!op.semCache) {
    const c = cacheLerGrande_(chave);
    if (c) return JSON.parse(c);
  }
  const est = montarEstruturaSemCache_(pastaId);
  if (!est.fatal) cacheGravarGrande_(chave, JSON.stringify(est), CACHE_ESTRUTURA_SEG);
  return est;
}

function montarEstruturaSemCache_(pastaId) {
  const vazio = (msg) => ({ fatal: msg, pecas: [], imagens: [], avisos: [], totais: { pecas: 0, telas: 0 } });
  let pasta;
  try {
    pasta = DriveApp.getFolderById(pastaId);
    pasta.getName();
  } catch (e) {
    let conta = '';
    try { conta = Session.getEffectiveUser().getEmail(); } catch (e2) { /* sem e-mail disponível */ }
    return vazio('Não consegui abrir a pasta' + (conta ? ' com a conta ' + conta : '') +
      '. Compartilhe a pasta com essa conta (Leitor já basta) ou confira se o link está certo. Depois, cole o link de novo ou use Aprovações → Gerar link desta linha.');
  }

  const avisos = [];
  const imagens = []; // lista de { id, atualizado } — a página só conhece o índice
  let maisRecente = 0;
  const marcar = (data) => { const t = data.getTime(); if (t > maisRecente) maisRecente = t; return t; };
  const videosLista = []; // vídeos da pasta (a página recebe só o número)
  const registrarVideo = (f) => { videosLista.push({ id: f.getId(), atualizado: marcar(f.getLastUpdated()), tamanho: f.getSize(), mime: f.getMimeType(), nome: f.getName() }); return videosLista.length - 1; };
  const registrarImagem = (f) => { imagens.push({ id: f.getId(), atualizado: marcar(f.getLastUpdated()) }); return imagens.length - 1; };

  // --- arquivos na raiz: doc de textos e logo ---
  let doc = null, logo = null;
  const docsSoltos = [];
  const atalhosDePasta = []; // atalhos do Drive que apontam para pastas (valem como subpastas)
  let soltosNaRaiz = 0;
  const raiz = pasta.getFiles();
  while (raiz.hasNext()) {
    const f = raiz.next();
    const alvoPasta = pastaDoAtalho_(f);
    if (alvoPasta) { atalhosDePasta.push(alvoPasta); continue; }
    const n = semAcento_(f.getName());
    const mime = f.getMimeType();
    if (!doc && /texto|legenda|copy|stories|feed/.test(n) && ehDocDeTexto_(f)) doc = alvoDoAtalho_(f);
    else if (ehDocDeTexto_(f) && !/respostas do cliente/.test(n)) docsSoltos.push(f);
    else if (logo === null && /logo/.test(n) && ehImagem_(mime, f.getName())) logo = registrarImagem(f);
    else if (ehImagem_(mime, f.getName()) || /^video\//.test(mime)) soltosNaRaiz++;
  }

  // Um único doc solto na pasta do projeto, com qualquer nome, também vale como "Textos"
  if (!doc && docsSoltos.length === 1) doc = alvoDoAtalho_(docsSoltos[0]);

  // --- subpastas = peças ---
  const subs = [];
  const it = pasta.getFolders();
  while (it.hasNext()) subs.push(it.next());
  atalhosDePasta.forEach((f) => subs.push(f));
  subs.sort((a, b) => compararNatural_(a.getName(), b.getName()));

  let pecas = [];
  const processar = (sf, tipoPai, docPai, nomePai, idxFilho, totalFilhos, revPai) => {
    const nome = (nomePai ? nomePai + ' / ' : '') + sf.getName();
    // Pasta com nome de revista ("Vogue", "GQ", "Glamour"…): as peças de dentro saem no perfil dessa revista
    const rev = revistaDaPasta_(sf.getName()) || revPai || null;
    let tipo = detectarTipo_(sf.getName()) || tipoPai;
    // Dentro de uma pasta Instazine, subpastas "Feed", "Post" ou "Carrossel" continuam sendo instazine
    if (tipoPai === 'instazine' && (tipo === 'feed' || tipo === 'carrossel')) tipo = 'instazine';
    if (/fotos enviadas|^\s*ajustes\s*$/.test(semAcento_(sf.getName()))) return; // fotos que o cliente mandou e doc de ajustes
    if (!tipo) {
      // Pasta sem tipo no nome (ex.: "Instagram"): procura as peças dentro dela
      const dentro = [];
      const itD = sf.getFolders();
      while (itD.hasNext()) dentro.push(itD.next());
      dentro.sort((a, b) => compararNatural_(a.getName(), b.getName()));
      const antes = pecas.length;
      // doc de textos dentro desta pasta (ex.: "Textos" na pasta Vogue) vale para as peças de dentro
      let docC = null;
      const fsC = sf.getFiles();
      while (fsC.hasNext()) { const f = fsC.next(); if (ehDocDeTexto_(f)) { docC = alvoDoAtalho_(f); break; } }
      dentro.forEach((fi) => processar(fi, null, docC || docPai, nome, 0, 1, rev));
      if (pecas.length === antes) avisos.push('Subpasta "' + nome + '" não reconhecida (o nome precisa ter Feed, Carrossel, Instazine, Stories, Reels, TikTok, YouTube ou Site)');
      return;
    }
    const m = nomePai ? null : nome.match(/^\s*(\d+)/);
    const imgs = [], videos = [], ignorados = [], filhosAtalho = [];
    let docSub = null;
    const fs = sf.getFiles();
    while (fs.hasNext()) {
      let f = fs.next();
      const alvoPasta = pastaDoAtalho_(f);
      if (alvoPasta) { filhosAtalho.push(alvoPasta); continue; } // atalho para pasta: vale como subpasta
      // Atalho do Drive: usa o arquivo de verdade
      if (f.getMimeType() === 'application/vnd.google-apps.shortcut') {
        try { f = DriveApp.getFileById(f.getTargetId()); } catch (e) { ignorados.push(f.getName() + ' (atalho sem acesso)'); continue; }
      }
      const mime = f.getMimeType();
      if (ehImagem_(mime, f.getName())) imgs.push(f);
      else if (!docSub && ehDocDeTexto_(f)) docSub = alvoDoAtalho_(f);
      else if (/^video\//.test(mime) || /\.(mp4|mov|m4v)$/i.test(f.getName())) videos.push(f);
      else ignorados.push(f.getName());
    }
    // Subpastas dentro desta pasta (ex.: Reels/Reels 1, Reels/Reels 2): cada uma vira uma peça do mesmo tipo
    const filhos = [];
    const itF = sf.getFolders();
    while (itF.hasNext()) filhos.push(itF.next());
    filhosAtalho.forEach((f) => filhos.push(f));
    filhos.sort((a, b) => compararNatural_(a.getName(), b.getName()));
    filhos.forEach((fi, k) => processar(fi, tipo, docSub || docPai, nome, k, filhos.length, rev));
    if (filhos.length && !imgs.length && !videos.length) return; // pasta só com subpastas
    const herdouDoc = !docSub && docPai;
    if (!docSub) docSub = docPai || null;
    // Stories em vídeo: o vídeo entra como tela (a página mostra a miniatura e abre o vídeo no Drive)
    if (tipo === 'stories' && videos.length) { videos.forEach((v) => { v._telaVideo = true; imgs.push(v); }); videos.length = 0; }
    // TikTok em telas (modo foto): várias imagens sem vídeo, ou fotos e vídeos misturados ("Tela 1.jpg", "Tela 2.mp4"…).
    // Uma imagem chamada capa/cover/thumb indica TikTok de vídeo normal (capa + vídeo).
    const ehCapa = (f) => /capa|cover|thumb/.test(semAcento_(f.getName()));
    const ehTela = (f) => /^\s*(tela|card|slide)\b/.test(semAcento_(f.getName()));
    let fotosTk = false;
    if (tipo === 'tiktok') {
      if (!videos.length && imgs.length > 1) fotosTk = true;
      else if (videos.length && imgs.length && !imgs.some(ehCapa) &&
        (imgs.length + videos.length > 2 || imgs.concat(videos).some(ehTela))) fotosTk = true;
    }
    // Carrossel e TikTok em telas: cada vídeo vira uma tela/card (a página mostra a miniatura e abre o vídeo no Drive)
    const misturar = (tipo === 'tiktok' && fotosTk) || tipo === 'carrossel' || tipo === 'instazine' || (tipo === 'feed' && imgs.length + videos.length > 1);
    if (misturar && videos.length) { videos.forEach((v) => { v._telaVideo = true; imgs.push(v); }); videos.length = 0; }
    imgs.sort((a, b) => compararNatural_(a.getName(), b.getName()));
    // Feed com mais de uma imagem é um carrossel
    if (tipo === 'feed' && imgs.length > 1) tipo = 'carrossel';
    // Arquivos chamados "instazine…" dentro de uma pasta Feed/Carrossel: é um instazine
    if ((tipo === 'feed' || tipo === 'carrossel') && imgs.some((f) => /insta\s*-?\s*zine/.test(semAcento_(f.getName())))) tipo = 'instazine';
    // Stories: a tela de abertura (preta com logos) vai sempre em primeiro
    if (tipo === 'stories') {
      const iAb = imgs.findIndex((f) => ehAbertura_(f.getName()));
      if (iAb > 0) imgs.unshift(imgs.splice(iAb, 1)[0]);
    }
    const mapaImg = (f) => ({
      idx: registrarImagem(f),
      video: f._telaVideo ? registrarVideo(f) : null,
      nome: f.getName(),
      heic: /heic|heif/i.test(f.getMimeType() + ' ' + f.getName()),
      abertura: tipo === 'stories' && ehAbertura_(f.getName()),
    });
    // Reels/TikTok com vários vídeos na mesma pasta: cada vídeo vira um post
    if ((tipo === 'reels' || tipo === 'tiktok') && videos.length > 1) {
      videos.sort((a, b) => compararNatural_(a.getName(), b.getName()));
      const numDe = (n) => { const x = semAcento_(n).match(/(\d+)\D*$/); return x ? parseInt(x[1], 10) : null; };
      const livres = imgs.slice();
      videos.forEach((v, k) => {
        const nv = numDe(v.getName());
        let cap = livres.find((f) => nv != null && numDe(f.getName()) === nv);
        if (!cap) cap = livres[0];
        if (cap) livres.splice(livres.indexOf(cap), 1);
        pecas.push({
          num: null, numExplicito: false, tipo, revista: rev, pastaId: sf.getId(), nomePasta: nome, subIndex: k, subTotal: videos.length,
          imagens: cap ? [mapaImg(cap)] : [{ idx: registrarImagem(v), nome: v.getName(), daVideo: true }],
          videos: [{ idx: registrarVideo(v), nome: v.getName() }], ignorados: k ? [] : ignorados, docSub,
        });
      });
      return;
    }
    pecas.push({
      num: m ? parseInt(m[1], 10) : null, numExplicito: !!m,
      tipo, revista: rev, pastaId: sf.getId(), nomePasta: nome,
      // TikTok sem vídeo e com várias imagens: telas estáticas (modo foto do TikTok, desliza para o lado)
      fotos: fotosTk,
      subIndex: herdouDoc ? idxFilho : undefined, subTotal: herdouDoc ? totalFilhos : undefined,
      imagens: (!imgs.length && videos.length && (tipo === 'reels' || tipo === 'tiktok' || tipo === 'youtube'))
        ? [{ idx: registrarImagem(videos[0]), nome: videos[0].getName(), daVideo: true }]
        : imgs.map(mapaImg),
      videos: videos.map((f) => ({ idx: registrarVideo(f), nome: f.getName() })), ignorados, docSub,
    });
  };
  subs.forEach((sf) => processar(sf, null, null, '', 0, 1));
  // Link colado é o de uma pasta de peça (ex.: a própria pasta "Stories"): usa ela mesma como a peça
  // (as pastas que o próprio sistema cria, "Fotos enviadas pelo cliente" e "Ajustes", não contam como subpastas)
  if (!pecas.length && detectarTipo_(pasta.getName())) {
    processar(pasta, null, null, '', 0, 1);
    // o doc desta pasta é o doc da própria peça (ex.: "Legenda"), não o doc geral do projeto
    if (pecas.length) doc = null;
    if (pecas.length) avisos.push('O link é da pasta "' + pasta.getName() + '" (uma peça só). Se o projeto tiver outras peças, cole o link da pasta que contém todas (Stories, Feed, Instazine…)');
  }

  if (!pecas.length) {
    return vazio(avisos.length
      ? 'Nenhuma subpasta de peça reconhecida. ' + avisos.join(' · ')
      : (soltosNaRaiz
        ? 'A pasta "' + pasta.getName() + '" tem ' + soltosNaRaiz + ' imagem(ns)/vídeo(s) soltos, mas nenhuma subpasta. Confira se o link é o da pasta do PROJETO (a que tem dentro as pastas Stories, Feed, Instazine…). Se for, separe os arquivos em subpastas com o tipo no nome.'
        : 'A pasta "' + pasta.getName() + '" está vazia ou sem subpastas. Confira se o link é o da pasta do PROJETO (a que tem dentro as pastas Stories, Feed, Instazine…).'));
  }

  // Numeração: subpastas sem número entram depois, na ordem do nome
  const usados = {};
  let maior = 0;
  pecas.forEach((p) => { if (p.num != null) maior = Math.max(maior, p.num); });
  pecas.forEach((p) => {
    if (p.num == null) p.num = ++maior;
    if (usados[p.num]) avisos.push('Duas subpastas com o número ' + p.num + ' ("' + usados[p.num] + '" e "' + p.nomePasta + '")');
    usados[p.num] = p.nomePasta;
  });
  pecas.sort((a, b) => a.num - b.num);

  // --- textos ---
  let docAtualizado = 0;
  const lerDoc = (f) => {
    docAtualizado = Math.max(docAtualizado, marcar(f.getLastUpdated()));
    try {
      const mime = f.getMimeType();
      if (mime === MimeType.GOOGLE_DOCS) return textoDoGoogleDoc_(DocumentApp.openById(f.getId()));
      if (/wordprocessingml/.test(mime) || /\.docx$/i.test(f.getName())) return lerDocx_(f.getBlob());
      return f.getBlob().getDataAsString('UTF-8');
    } catch (e) {
      avisos.push('Não consegui ler o doc "' + f.getName() + '"');
      return '';
    }
  };
  let textos = { pecas: {}, semNumero: [], temMarcacao: false, paragrafos: [], implicita: false };
  const temDocSub = pecas.some((p) => p.docSub);
  let brutoRaiz = '';
  const textoSite = {};
  const docDoSite = {}; // doc de onde veio o texto da matéria (vira o link "abrir no Docs")
  if (doc) {
    brutoRaiz = lerDoc(doc);
    textos = interpretarTextos_(brutoRaiz);
    if (textos.implicita) avisos.push('O doc não tem "Peça 1", "Peça 2"…; os textos foram usados na Peça 1');
  } else if (!temDocSub) {
    avisos.push('Doc de textos não encontrado (crie um Google Doc chamado "Textos" na pasta do projeto ou dentro de cada subpasta)');
  }

  // Liga cada bloco do doc a uma subpasta: primeiro pelo número, depois pelo tipo
  const textoDe = {};
  const lista = Object.keys(textos.pecas).map((n) => ({ n: Number(n), t: textos.pecas[n], usado: false }))
    .concat(textos.semNumero.map((t) => ({ n: null, t, usado: false })));
  pecas.forEach((p) => {
    if (!p.numExplicito) return; // subpasta sem número: liga só pelo tipo (na ordem)
    const d = lista.find((x) => !x.usado && x.n === p.num && (!x.t.tipo || tiposCombinam_(x.t.tipo, p.tipo)));
    if (d) { d.usado = true; textoDe[p.num] = d.t; }
  });
  pecas.forEach((p) => {
    if (textoDe[p.num]) return;
    const d = lista.find((x) => !x.usado && x.t.tipo === p.tipo) || lista.find((x) => !x.usado && tiposCombinam_(x.t.tipo, p.tipo));
    if (d) { d.usado = true; textoDe[p.num] = d.t; }
  });
  // Vários vídeos na mesma pasta com um bloco só no doc (ex.: "Legenda 1:", "Legenda 2:"): compartilham o bloco
  pecas.forEach((p) => {
    if (textoDe[p.num] || !p.subTotal) return;
    const irmao = pecas.find((q) => q.pastaId === p.pastaId && q !== p && textoDe[q.num]);
    if (irmao && textoDe[irmao.num].legendas) textoDe[p.num] = textoDe[irmao.num];
  });
  lista.filter((x) => !x.usado).forEach((x) => {
    avisos.push('O doc tem textos ' + (x.t.tipo ? 'de ' + TIPOS[x.t.tipo].nome + ' ' : '') + (x.n ? '(Peça ' + x.n + ') ' : '') + 'sem subpasta correspondente');
  });

  // Telas numeradas dos stories (a abertura não entra na contagem)
  const numerosDasTelas = (p) => p.imagens.filter((i) => !i.abertura).map((_, k) => k + 1);

  // Doc sem marcações: distribui os parágrafos em ordem
  if (doc && !textos.temMarcacao && textos.paragrafos.length) {
    const ps = textos.paragrafos.slice();
    pecas.forEach((p) => {
      const t = textoDe[p.num] = novaPecaTexto_();
      if (p.tipo === 'stories') numerosDasTelas(p).forEach((k) => { if (ps.length) t.telas[k] = { texto: ps.shift(), link: '' }; });
      else if (ps.length) t.legenda = ps.shift();
    });
    avisos.push('O doc não tem marcações ("Tela 1", "Feed"…); os parágrafos foram distribuídos pela ordem. Confira na prévia');
    if (ps.length) avisos.push('Sobraram ' + ps.length + ' parágrafo(s) do doc sem tela');
  }

  // Docs dentro das subpastas (ex.: "Legenda" na pasta Feed): valem para aquela peça
  pecas.forEach((p) => {
    if (!p.docSub) return;
    const bruto = lerDoc(p.docSub);
    if (!bruto.trim()) return;
    if (p.tipo === 'site') { textoSite[p.num] = bruto; docDoSite[p.num] = p.docSub; return; }
    const lido = interpretarTextos_(bruto);
    const base = textoDe[p.num] = textoDe[p.num] || novaPecaTexto_();
    const doTipo = Object.keys(lido.pecas).sort((a, b) => a - b).map((k) => lido.pecas[k]).concat(lido.semNumero)
      .filter((x) => !x.tipo || tiposCombinam_(x.tipo, p.tipo));
    const cand = doTipo[p.subIndex || 0] || doTipo[0] ||
      Object.keys(lido.pecas).map((k) => lido.pecas[k])[0] || lido.semNumero[0];
    const textoTodo = bruto.replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
    const ehPost = ['feed', 'carrossel', 'instazine', 'reels', 'tiktok', 'youtube'].indexOf(p.tipo) >= 0 && !p.fotos;
    if (lido.temMarcacao && cand && ehPost && !cand.legenda && !cand.tituloVideo) {
      // Doc da peça sem "Legenda:" marcada (ex.: legenda com créditos "Vídeo: @fulano" no fim):
      // o texto inteiro é a legenda; "Vídeo:", "Capa:" etc. não viram campos
      base.legenda = textoTodo;
      if (cand.tipo) base.tipo = cand.tipo;
    } else if (lido.temMarcacao && cand) {
      Object.keys(cand.telas).forEach((k) => { base.telas[k] = cand.telas[k]; });
      ['abertura', 'tituloVideo', 'legenda', 'video', 'capa', 'link'].forEach((k) => { if (cand[k]) base[k] = cand[k]; });
      if (cand.tipo) base.tipo = cand.tipo; // ex.: doc "Instazine" dentro de uma pasta Feed
    } else if (p.tipo === 'stories') {
      const ps = lido.paragrafos.slice();
      numerosDasTelas(p).forEach((k) => { if (ps.length) base.telas[k] = { texto: ps.shift(), link: '' }; });
    } else {
      base.legenda = textoTodo;
    }
  });

  // Site sem doc próprio: usa o trecho "Site" / "Matéria" do doc Textos
  pecas.forEach((p) => {
    if (p.tipo === 'site' && !textoSite[p.num] && brutoRaiz) { textoSite[p.num] = extrairSecaoSite_(brutoRaiz); docDoSite[p.num] = doc; }
  });

  // --- monta as peças finais ---
  let totalTelas = 0;
  const final = pecas.map((p) => {
    let t = textoDe[p.num] || novaPecaTexto_();
    // Pasta Feed/Carrossel cujo bloco no doc se chama "Instazine": é um instazine
    if (t.tipo === 'instazine' && (p.tipo === 'feed' || p.tipo === 'carrossel')) p.tipo = 'instazine';
    const tipo = TIPOS[p.tipo];
    const rot = 'Peça ' + p.num + ' (' + tipo.nome + ')';
    const comTexto = (s) => (s ? docAtualizado : 0);

    if (t.tipo && !tiposCombinam_(t.tipo, p.tipo)) avisos.push('Peça ' + p.num + ': no doc está como ' + TIPOS[t.tipo].nome + ', mas a subpasta é ' + tipo.nome);
    const heic = p.imagens.filter((i) => i.heic).length;
    if (heic) avisos.push(rot + ': ' + heic + ' imagem(ns) HEIC; confira na prévia e, se não aparecer, exporte em JPG');
    p.ignorados.forEach((n) => avisos.push(rot + ': arquivo "' + n + '" ignorado'));

    const qtdTextos = Object.keys(t.telas).length;
    const temAbertura = p.imagens.length > 0 && !!p.imagens[0].abertura;
    const qtdNumeradas = p.imagens.length - (temAbertura ? 1 : 0);
    const maiorTexto = qtdTextos ? Math.max.apply(null, Object.keys(t.telas).map(Number)) : 0;

    const peca = {
      num: p.num, tipo: p.tipo, tipoNome: tipo.nome + (p.revista ? ' · ' + NOME_DA_REVISTA[p.revista] : ''), revista: p.revista || null,
      titulo: t.titulo || '',
      telas: [], post: null,
    };

    if (p.tipo === 'stories' || p.tipo === 'carrossel' || p.tipo === 'instazine') {
      if (!p.imagens.length) avisos.push(rot + ' não tem imagens');
      if (p.tipo === 'stories' && qtdTextos && qtdTextos !== qtdNumeradas) {
        avisos.push('Peça ' + p.num + ' tem ' + qtdNumeradas + ' telas' + (temAbertura ? ' (fora a abertura)' : '') + ' e ' + qtdTextos + ' textos');
      } else if (maiorTexto > qtdNumeradas) {
        avisos.push('Peça ' + p.num + ': o doc tem texto para ' + tipo.unidade + ' ' + maiorTexto + ', mas só há ' + qtdNumeradas + ' imagens');
      }
      let numero = 0;
      peca.telas = p.imagens.map((img) => {
        const ehAb = !!img.abertura;
        if (!ehAb) numero++;
        const tx = ehAb ? { texto: t.abertura || '', link: '', linkTexto: '' } : (t.telas[numero] || { texto: '', link: '', linkTexto: '' });
        const im = imagens[img.idx];
        const item = {
          chave: 'i' + hashCurto_(im.id).slice(0, 12),
          rotulo: ehAb ? 'Abertura' : tipo.unidade + ' ' + numero,
          sig: hashCurto_([im.id, im.atualizado, tx.texto, tx.link, tx.linkTexto || ''].join('|')),
          atualizado: Math.max(im.atualizado, comTexto(tx.texto || tx.link)),
        };
        // A tela de abertura (preta com logos) é só exibida: não precisa de aprovação
        const vt = img.video != null ? videosLista[img.video] : null;
        return {
          img: img.idx, rotulo: item.rotulo, texto: tx.texto, link: tx.link, linkTexto: tx.linkTexto || '', item: ehAb ? null : item,
          videoUrl: vt ? 'https://drive.google.com/file/d/' + vt.id + '/view' : '',
          videoIdx: vt && p.tipo !== 'stories' && vt.tamanho <= LIMITE_VIDEO_LEVE ? img.video : null,
        };
      });
      peca.liberar = p.imagens.filter((i) => i.video != null).map((i) => videosLista[i.video].id);
      totalTelas += peca.telas.length;
      if (p.tipo === 'stories') {
        const numeradas = peca.telas.filter((x) => x.item);
        const comTxt = numeradas.filter((x) => x.texto).length;
        if (numeradas.length && !comTxt) {
          avisos.push(rot + ': nenhuma tela com texto. Confira o doc "' + (p.docSub ? p.docSub.getName() : 'Textos') + '" (ex.: "tela 01" e o texto na linha de baixo)');
        } else if (comTxt < numeradas.length) {
          avisos.push(rot + ': ' + comTxt + ' de ' + numeradas.length + ' telas com texto (sem texto: ' +
            numeradas.filter((x) => !x.texto).map((x) => x.rotulo).join(', ') + ')');
        }
      }
      if (p.tipo === 'carrossel' || p.tipo === 'instazine') {
        if (!t.legenda) avisos.push(rot + ' sem legenda no doc');
        peca.post = {
          legenda: t.legenda,
          item: {
            chave: 'l' + hashCurto_(p.pastaId).slice(0, 12), rotulo: 'Legenda',
            sig: hashCurto_(t.legenda), atualizado: comTexto(t.legenda),
          },
        };
      } else if (t.legenda) {
        peca.post = { legenda: t.legenda, item: null }; // legenda de stories: só exibida
      }
    } else if (p.tipo === 'feed') {
      if (!p.imagens.length) avisos.push(rot + ' não tem imagem');
      if (p.imagens.length > 1) avisos.push(rot + ' tem ' + p.imagens.length + ' imagens; só a primeira aparece (para várias, use Carrossel)');
      if (!t.legenda) avisos.push(rot + ' sem legenda no doc');
      const im = p.imagens.length ? imagens[p.imagens[0].idx] : null;
      peca.post = {
        img: p.imagens.length ? p.imagens[0].idx : null,
        legenda: t.legenda, link: t.link,
        item: {
          chave: 'p' + hashCurto_(p.pastaId).slice(0, 12), rotulo: 'Post',
          sig: hashCurto_([im ? im.id + im.atualizado : '', t.legenda, t.link].join('|')),
          atualizado: Math.max(im ? im.atualizado : 0, comTexto(t.legenda)),
        },
      };
      totalTelas += 1;
    } else if (p.tipo === 'tiktok' && p.fotos) {
      // TikTok com telas estáticas: cada tela é aprovada separadamente, mais a legenda
      let numero = 0;
      peca.fotos = true;
      peca.telas = p.imagens.map((img) => {
        numero++;
        const tx = t.telas[numero] || { texto: '', link: '', linkTexto: '' };
        const im = imagens[img.idx];
        const item = {
          chave: 'i' + hashCurto_(im.id).slice(0, 12),
          rotulo: 'Tela ' + numero,
          sig: hashCurto_([im.id, im.atualizado, tx.texto].join('|')),
          atualizado: Math.max(im.atualizado, comTexto(tx.texto)),
        };
        const vt = img.video != null ? videosLista[img.video] : null;
        return {
          img: img.idx, rotulo: item.rotulo, texto: tx.texto, link: '', linkTexto: '', item,
          videoUrl: vt ? 'https://drive.google.com/file/d/' + vt.id + '/view' : '',
          videoIdx: vt && vt.tamanho <= LIMITE_VIDEO_LEVE ? img.video : null,
        };
      });
      peca.liberar = p.imagens.filter((i) => i.video != null).map((i) => videosLista[i.video].id);
      if (!t.legenda) avisos.push(rot + ' sem legenda no doc');
      peca.post = {
        legenda: t.legenda,
        item: {
          chave: 'k' + hashCurto_(p.pastaId + 'leg').slice(0, 12), rotulo: 'Legenda',
          sig: hashCurto_(t.legenda), atualizado: comTexto(t.legenda),
        },
      };
      totalTelas += peca.telas.length;
    } else if (p.tipo === 'reels' || p.tipo === 'tiktok') {
      if (p.subTotal > 1 && t.legendas) t = Object.assign({}, t, { legenda: t.legendas[(p.subIndex || 0) + 1] || '' });
      const capa = p.imagens.find((i) => /capa|cover|thumb/.test(semAcento_(i.nome))) || p.imagens[0];
      if (!capa) avisos.push(rot + ' sem imagem de capa');
      else if (capa.daVideo) avisos.push(rot + ': sem imagem de capa na pasta; usei a miniatura do vídeo');
      const vid = p.videos.length ? videosLista[p.videos[0].idx] : null;
      if (p.videos.length > 1) avisos.push(rot + ': há ' + p.videos.length + ' vídeos na pasta; só o primeiro ("' + p.videos[0].nome + '") aparece');
      if (!vid && !t.video) avisos.push(rot + ': não encontrei o vídeo na pasta (o cliente vai ver só a capa)');
      if (!t.legenda) avisos.push(rot + ' sem legenda no doc');
      const im = capa ? imagens[capa.idx] : null;
      peca.post = {
        img: capa ? capa.idx : null,
        legenda: t.legenda, roteiro: t.roteiro, audio: t.audio, video: t.video, capa: t.capa,
        videoId: vid ? vid.id : null,
        videoUrl: vid ? 'https://drive.google.com/file/d/' + vid.id + '/view' : '',
        item: {
          chave: (p.tipo === 'tiktok' ? 'k' : 'r') + hashCurto_(p.pastaId + (p.subTotal > 1 && vid ? vid.id : '')).slice(0, 12),
          rotulo: p.tipo === 'tiktok' ? 'TikTok' : 'Reels',
          sig: hashCurto_([im ? im.id + im.atualizado : '', vid ? vid.id + vid.atualizado : '', t.legenda, t.video, t.capa].join('|')),
          atualizado: Math.max(im ? im.atualizado : 0, comTexto(t.legenda || t.video || t.capa)),
        },
      };
      totalTelas += 1;
    } else if (p.tipo === 'youtube') {
      const capa = p.imagens.find((i) => /capa|cover|thumb/.test(semAcento_(i.nome))) || p.imagens[0];
      if (!capa) avisos.push(rot + ' sem imagem de capa (thumbnail)');
      const vid = p.videos.length ? videosLista[p.videos[0].idx] : null;
      if (p.videos.length > 1) avisos.push(rot + ': há ' + p.videos.length + ' vídeos na pasta; só o primeiro ("' + p.videos[0].nome + '") aparece');
      if (!vid && !t.video) avisos.push(rot + ': não encontrei o vídeo na pasta (o cliente vai ver só a capa)');
      if (!t.tituloVideo) avisos.push(rot + ' sem "Título:" no doc');
      const im = capa ? imagens[capa.idx] : null;
      peca.post = {
        img: capa ? capa.idx : null,
        titulo: t.tituloVideo, legenda: t.legenda, video: t.video,
        videoId: vid ? vid.id : null,
        videoUrl: vid ? 'https://drive.google.com/file/d/' + vid.id + '/view' : '',
        item: {
          chave: 'y' + hashCurto_(p.pastaId).slice(0, 12), rotulo: 'Vídeo',
          sig: hashCurto_([im ? im.id + im.atualizado : '', vid ? vid.id + vid.atualizado : '', t.tituloVideo, t.legenda, t.video].join('|')),
          atualizado: Math.max(im ? im.atualizado : 0, comTexto(t.tituloVideo || t.legenda || t.video)),
        },
      };
      totalTelas += 1;
    } else if (p.tipo === 'site') {
      if (!p.imagens.length && !(textoSite[p.num] || '').trim()) {
        avisos.push('Pasta "' + p.nomePasta + '" vazia; ignorada');
        return null;
      }
      peca.site = montarSite_(p, textoSite[p.num] || '', imagens, docAtualizado, avisos, rot);
      const dS = docDoSite[p.num];
      if (dS) {
        peca.site.docId = dS.getId();
        peca.site.docEditavel = dS.getMimeType() === MimeType.GOOGLE_DOCS;
        peca.site.docUrl = peca.site.docEditavel ? 'https://docs.google.com/document/d/' + dS.getId() + '/edit' : dS.getUrl();
      }
      totalTelas += 1;
    }
    return peca;
  }).filter(Boolean);

  // Ordem na página: primeiro as redes sociais, site por último.
  // Dentro do mesmo tipo, vale o número da subpasta. Depois, renumera 1, 2, 3…
  const ORDEM = { feed: 1, carrossel: 2, instazine: 2.5, stories: 3, reels: 4, tiktok: 5, youtube: 6, site: 9 };
  // Só separa por revista quando o projeto tem pastas de MAIS DE UMA revista (senão vale a coluna "Revista")
  const revistasNasPastas = {};
  final.forEach((pc) => { if (pc.revista) revistasNasPastas[pc.revista] = true; });
  if (Object.keys(revistasNasPastas).length <= 1) final.forEach((pc) => { pc.revista = null; pc.tipoNome = TIPOS[pc.tipo].nome; });
  // Com pastas por revista, a página agrupa por revista (Vogue, depois GQ, Glamour…) e, dentro dela, pelo tipo
  const ORDEM_REV = { vogue: 1, voguenoiva: 2, gq: 3, glamour: 4, casavogue: 5 };
  final.sort((a, b) => ((a.revista ? ORDEM_REV[a.revista] : 0) - (b.revista ? ORDEM_REV[b.revista] : 0)) || (ORDEM[a.tipo] - ORDEM[b.tipo]) || (a.num - b.num));
  final.forEach((pc, i) => { pc.num = i + 1; });

  return {
    atualizado: maisRecente,
    logo,
    pecas: final,
    imagens,
    videos: videosLista,
    avisos,
    fatal: null,
    totais: { pecas: final.length, telas: totalTelas },
  };
}

function novaPecaTexto_() {
  return { telas: {}, abertura: '', tituloVideo: '', legenda: '', roteiro: '', audio: '', video: '', capa: '', link: '', titulo: '', tipo: null };
}

/** Lista todos os itens avaliáveis do projeto, em ordem. */
function listarItens_(est) {
  const out = [];
  est.pecas.forEach((p) => {
    p.telas.forEach((t) => { if (t.item) out.push(Object.assign({ peca: p }, t.item)); });
    if (p.post && p.post.item) out.push(Object.assign({ peca: p }, p.post.item));
    if (p.site) out.push(Object.assign({ peca: p }, p.site.item)); // matéria: uma avaliação só
  });
  return out;
}

// ------------------------------------------------------------
//  LEITURA DO DOC "TEXTOS"
// ------------------------------------------------------------

/**
 * Interpreta o texto do doc. Tolerante a "Tela 1 -", "TELA 1:", "Tela1:",
 * marcadores de lista, linhas em branco e legendas com várias linhas.
 */
function interpretarTextos_(texto) {
  const res = { pecas: {}, semNumero: [], temMarcacao: false, paragrafos: [], implicita: false };
  const bruto = String(texto || '').replace(/\u00a0/g, ' ');
  res.paragrafos = bruto.split(/\r?\n[ \t]*\r?\n|\r[ \t]*\r/).map((s) => s.trim()).filter(Boolean);

  const RE_PECA = /^pe[çc]a\s*(\d+)?\s*(?:[-–—:.)]\s*)?(.*)$/i;
  // Linha que é só o nome do tipo: "Feed", "Stories", "Carrossel 2", "Reels:"
  const RE_TIPO_SOZINHO = /^(stories|story|feed|post|carross?e?l|carousel|insta\s*-?\s*zine|reels?|tik\s*tok|youtube|site|mat[ée]ria)\s*(\d+)?\s*[:.\-–—]?$/i;
  const legendaPadrao = (tp) => tp === 'feed' || tp === 'carrossel' || tp === 'instazine' || tp === 'reels' || tp === 'tiktok' || tp === 'youtube';
  const RE_CAMPO = /^(telas?|stor(?:y|ies)|frames?|quadros?|cards?|slides?|abertura|t[íi]tulo|descri[çc][ãa]o|legenda|caption|roteiro|[áa]udio|m[úu]sica|trilha|v[íi]deo|link|capa|texto)\s*(\d+)?(?:\s*(?:de|\/)\s*\d+)?\s*(?:[-–—:.)]|$)\s*(.*)$/i;
  const LIMPAR = /^[\s•●◦▪▫■□➤►✓✔*–—#>\[(-]+/;  // inclui # e > (ex.: "#tela 01")
  const nova = () => ({ telas: {}, abertura: '', tituloVideo: '', legenda: '', roteiro: '', audio: '', video: '', capa: '', link: '', titulo: '', tipo: null });

  let atual = null, campo = null, ultimaTela = null, autoTela = 0;
  const juntar = (a, b) => (a ? a + '\n' + b : b);

  bruto.split(/\r\n|\r|\n|\u000b/).forEach((linhaOriginal) => {
    const linha = linhaOriginal.trim();
    const limpa = linha.replace(LIMPAR, '').replace(/^\*\*|\*\*$/g, '').trim();

    if (!limpa) {
      if (campo) campo.alvo[campo.prop] += '\n';
      return;
    }

    // Cabeçalho de peça: "Peça 2 – Carrossel" (ou "Peça – Reels", sem número)
    let mp = limpa.match(RE_PECA);
    if (!(mp && (mp[1] || (detectarTipo_(mp[2]) && mp[2].length < 40)))) {
      let mt = limpa.match(RE_TIPO_SOZINHO);
      if (mt && mt[2] && /^stor/i.test(mt[1]) && (/^story$/i.test(mt[1]) || (atual && atual.tipo === 'stories'))) mt = null; // "Story 2" dentro dos stories = tela 2
      mp = mt ? [limpa, mt[2], mt[1]] : null;
    }
    if (mp) {
      atual = nova();
      atual.titulo = mp[2].replace(/^[-–—:.\s]+/, '').trim();
      atual.tipo = detectarTipo_(mp[2]);
      if (mp[1]) res.pecas[parseInt(mp[1], 10)] = atual;
      else res.semNumero.push(atual);
      ultimaTela = null; autoTela = 0;
      // No feed, carrossel e reels, o texto logo abaixo do título já é a legenda
      campo = legendaPadrao(atual.tipo) ? { alvo: atual, prop: 'legenda' } : null;
      res.temMarcacao = true;
      return;
    }

    // "Link do site" / "Link na bio" numa tela: é o sticker de link da tela
    if (ultimaTela && /^link\b/i.test(limpa) && !/^link\s*\d*\s*[-–—:.)]/i.test(limpa)) {
      const url = (limpa.match(/https?:\/\/[^\s\]]+/) || [''])[0];
      ultimaTela.link = url || ultimaTela.link || 'sticker';
      // "Link do site - Texto: Saiba mais aqui" na mesma linha
      const mt2 = limpa.match(/texto\s*:\s*(.+?)\s*[\])]?\s*$/i);
      if (mt2) { ultimaTela.linkTexto = mt2[1]; ultimaTela.esperaTextoLink = false; campo = { alvo: ultimaTela, prop: 'texto' }; return; }
      ultimaTela.esperaTextoLink = true;
      campo = null;
      return;
    }

    // Campo: "Tela 1: texto", "Legenda: …", "Link: …"
    const mc = limpa.match(RE_CAMPO) || limpa.replace(/^\d+[.)]\s+/, '').match(RE_CAMPO);
    if (mc) {
      res.temMarcacao = true;
      const chave = semAcento_(mc[1]);
      if (!atual) {
        // Doc começa direto em "tela 01": é texto de stories (ou carrossel, se for "card")
        atual = nova();
        atual.tipo = /^(tela|stor|frame|quadro)/.test(chave) ? 'stories' : /^(card|slide)/.test(chave) ? 'carrossel' : null;
        if (atual.tipo) res.semNumero.push(atual);
        else { res.pecas[1] = res.pecas[1] || atual; atual = res.pecas[1]; res.implicita = true; }
      }
      const n = mc[2] ? parseInt(mc[2], 10) : null;
      const valor = (mc[3] || '').trim();
      if (chave === 'texto' && !n && ultimaTela && ultimaTela.esperaTextoLink) {
        // "Texto: Conheça todos os detalhes" depois de "Link do site" = texto do sticker
        ultimaTela.linkTexto = valor;
        ultimaTela.esperaTextoLink = false;
        campo = { alvo: ultimaTela, prop: 'texto' }; // o que vier depois continua na tela
      } else if (chave === 'texto' && !n && ultimaTela) {
        // "Texto: …" logo depois de uma tela: faz parte da tela
        if (valor) ultimaTela.texto = juntar(ultimaTela.texto, valor);
        campo = { alvo: ultimaTela, prop: 'texto' };
      } else if (/^(tela|stor|frame|quadro|card|slide)/.test(chave) || (chave === 'texto' && n)) {
        const idx = n || autoTela + 1;
        autoTela = Math.max(autoTela, idx);
        const t = atual.telas[idx] = atual.telas[idx] || { texto: '', link: '' };
        if (valor) t.texto = juntar(t.texto, valor);
        campo = { alvo: t, prop: 'texto' };
        ultimaTela = t;
      } else if (chave === 'link') {
        const url = (valor.match(/https?:\/\/\S+/) || [valor])[0];
        if (ultimaTela) ultimaTela.link = url; else atual.link = url;
        campo = null;
      } else {
        const prop = {
          abertura: 'abertura', titulo: 'tituloVideo', descricao: 'legenda', legenda: 'legenda', caption: 'legenda', texto: 'legenda', roteiro: 'roteiro',
          audio: 'audio', musica: 'audio', trilha: 'audio', video: 'video', capa: 'capa',
        }[chave];
        if (prop === 'legenda' && n && (chave === 'legenda' || chave === 'caption')) {
          // "Legenda 1:", "Legenda 2:" (vários reels na mesma pasta)
          atual.legendas = atual.legendas || {};
          atual.legendas[n] = valor;
          campo = { alvo: atual.legendas, prop: n };
          if (n === 1 && !atual.legenda) atual.legenda = valor;
        } else {
          if (valor) atual[prop] = juntar(atual[prop], valor);
          campo = { alvo: atual, prop };
        }
      }
      return;
    }

    // Continuação do campo anterior (legenda com várias linhas etc.)
    if (campo) {
      const alvo = campo.alvo;
      alvo[campo.prop] = alvo[campo.prop] ? alvo[campo.prop] + '\n' + linha : linha;
    }
  });

  // Limpeza final: tira espaços nas pontas e linhas em branco em excesso
  const arrumar = (s) => String(s || '').replace(/[ \t]+\n/g, '\n').replace(/\n{3,}/g, '\n\n').trim();
  const todas = Object.keys(res.pecas).map((k) => res.pecas[k]).concat(res.semNumero);
  todas.forEach((p) => {
    ['abertura', 'tituloVideo', 'legenda', 'roteiro', 'audio', 'capa'].forEach((k) => { p[k] = arrumar(p[k]); });
    if (p.legendas) Object.keys(p.legendas).forEach((k) => { p.legendas[k] = arrumar(p.legendas[k]); });
    p.video = (arrumar(p.video).match(/https?:\/\/\S+/) || [arrumar(p.video)])[0];
    Object.keys(p.telas).forEach((k) => { p.telas[k].texto = arrumar(p.telas[k].texto); });
  });
  return res;
}

// ------------------------------------------------------------
//  SITE (matéria)
// ------------------------------------------------------------

/** Pega no doc Textos o trecho que começa em "Site" ou "Matéria" até a próxima peça. */
function extrairSecaoSite_(bruto) {
  const linhas = String(bruto || '').split(/\r\n|\r|\n|\u000b/);
  const limpar = (l) => l.replace(/^[\s•●◦▪*–—-]+/, '').replace(/\*\*/g, '').trim();
  const ehSite = (l) => /^(pe[çc]a\s*\d*\s*[-–—:.)]?\s*)?(site|mat[ée]ria)\s*\d*\s*[:.\-–—]?$/i.test(limpar(l));
  const ehOutra = (l) => /^(pe[çc]a\s*\d*\s*[-–—:.)]?\s*)?(stories|story|feed|post|carross?e?l|carousel|reels?)\s*\d*\s*[:.\-–—]?$/i.test(limpar(l)) ||
    /^pe[çc]a\s*\d+/i.test(limpar(l));
  const ini = linhas.findIndex(ehSite);
  if (ini < 0) return '';
  const out = [];
  for (let i = ini + 1; i < linhas.length; i++) {
    if (ehOutra(linhas[i]) && !ehSite(linhas[i])) break;
    out.push(linhas[i]);
  }
  return out.join('\n');
}

/**
 * Lê o doc da matéria. Aceita:
 *   Chapéu: …  Título: …  Linha fina: …  Autor: …  Legenda da capa: …
 *   Texto:  (parágrafos, um por linha)
 *   Intertítulo: …
 *   Imagem 2: legenda — Foto: crédito    (ou [imagem 2])
 * Sem marcações: 1ª linha = título, 2ª = linha fina, o resto = texto.
 */
function interpretarMateria_(texto) {
  const m = { chapeu: '', titulo: '', linhaFina: '', autor: '', legendaCapa: '', blocos: [], marcado: false };
  const RE = /^(chap[ée]u|t[íi]tulo|linha\s*fina|subt[íi]tulo|autora?|por|legenda\s*(?:da\s*)?capa|legenda|texto|corpo|inter\s*-?\s*t[íi]tulo|imagem|foto)\s*(\d+)?\s*(?:[-–—:.)]|$)\s*(.*)$/i;
  const RE_COLCHETE = /^\[\s*(imagem|foto)\s*(\d+)?\s*\]\s*(.*)$/i;
  const linhas = String(texto || '').replace(/\u00a0/g, ' ').split(/\r\n|\r|\n|\u000b/).map((l) => l.trim());
  let espera = null;  // campo de cabeçalho esperando valor na próxima linha
  let inter = '';
  const par = (t) => { m.blocos.push({ tipo: 'p', texto: t, inter }); inter = ''; };
  linhas.forEach((linha) => {
    if (!linha) return;
    const limpa = linha.replace(/^[\s•●◦▪*]+/, '').replace(/\*\*/g, '').trim();
    const mc = limpa.match(RE_COLCHETE) || limpa.match(RE);
    if (mc) {
      const chave = semAcento_(mc[1]).replace(/\s|-/g, '');
      const n = mc[2] ? parseInt(mc[2], 10) : null;
      const valor = (mc[3] || '').trim();
      m.marcado = true;
      espera = null;
      const cab = { chapeu: 'chapeu', titulo: 'titulo', linhafina: 'linhaFina', subtitulo: 'linhaFina', autor: 'autor', autora: 'autor', por: 'autor', legendacapa: 'legendaCapa', legendadacapa: 'legendaCapa' }[chave];
      if (cab) { if (valor) m[cab] = valor; else espera = cab; return; }
      if (chave === 'imagem' || chave === 'foto') { m.blocos.push({ tipo: 'img', n, legenda: valor }); return; }
      if (chave === 'legenda') {
        const ult = m.blocos[m.blocos.length - 1];
        if (ult && ult.tipo === 'img' && !ult.legenda) ult.legenda = valor;
        else if (!m.blocos.length) m.legendaCapa = valor;
        else if (valor) par(valor);
        return;
      }
      if (chave === 'intertitulo') { inter = valor; return; }
      if (chave === 'texto' || chave === 'corpo') { if (valor) par(valor); return; }
    }
    if (espera) { m[espera] = linha; espera = null; return; }
    par(linha);
  });
  if (!m.marcado) {
    const ps = m.blocos.filter((b) => b.tipo === 'p').map((b) => b.texto);
    m.titulo = ps.shift() || '';
    m.linhaFina = ps.shift() || '';
    m.blocos = ps.map((t) => ({ tipo: 'p', texto: t, inter: '' }));
  }
  return m;
}

function montarSite_(p, texto, imagens, docAtualizado, avisos, rot) {
  const mat = interpretarMateria_(texto);
  const comTexto = (s) => (s ? docAtualizado : 0);
  if (!texto.trim()) avisos.push(rot + ': não encontrei o texto da matéria (coloque um Google Doc dentro da pasta Site, ou um trecho "Site" no doc Textos)');
  else if (!mat.titulo) avisos.push(rot + ' sem título no doc');

  const imgs = p.imagens.slice();
  let iCapa = imgs.findIndex((i) => /capa|destaque|principal|abertura/.test(semAcento_(i.nome)));
  if (iCapa < 0) iCapa = 0;
  const capa = imgs.length ? imgs.splice(iCapa, 1)[0] : null;
  if (!capa) avisos.push(rot + ' sem imagem de capa');
  const porNum = {};
  imgs.forEach((im, k) => {
    const mm = semAcento_(im.nome).match(/(\d+)\D*$/);
    im.n = mm ? parseInt(mm[1], 10) : k + 1;
    if (!porNum[im.n]) porNum[im.n] = im;
  });

  const base = 's' + hashCurto_(p.pastaId).slice(0, 8);
  const itemImg = (im, rotulo, legenda) => {
    const reg = imagens[im.idx];
    return {
      chave: 'i' + hashCurto_(reg.id).slice(0, 12), rotulo,
      sig: hashCurto_([reg.id, reg.atualizado, legenda].join('|')),
      atualizado: Math.max(reg.atualizado, comTexto(legenda)),
    };
  };

  const usadas = [];
  const blocos = [];
  let nPar = 0;
  const citouImagem = mat.blocos.some((b) => b.tipo === 'img');
  mat.blocos.forEach((b) => {
    if (b.tipo === 'img') {
      const im = b.n != null ? porNum[b.n] : imgs.find((x) => usadas.indexOf(x) < 0);
      if (!im || usadas.indexOf(im) >= 0) { avisos.push(rot + ': o doc cita a Imagem ' + (b.n || '') + ', mas ela não está na pasta'); return; }
      usadas.push(im);
      blocos.push({ tipo: 'img', img: im.idx, legenda: b.legenda, item: itemImg(im, 'Imagem ' + im.n, b.legenda) });
    } else {
      nPar++;
      blocos.push({
        tipo: 'p', texto: b.texto, inter: b.inter,
        item: {
          chave: base + 'p' + nPar, rotulo: 'Parágrafo ' + nPar,
          sig: hashCurto_(b.inter + '|' + b.texto), atualizado: docAtualizado,
        },
      });
    }
  });
  // Imagens que o doc não citou
  const sobra = imgs.filter((x) => usadas.indexOf(x) < 0);
  if (sobra.length) {
    const fazBloco = (im) => ({ tipo: 'img', img: im.idx, legenda: '', item: itemImg(im, 'Imagem ' + im.n, '') });
    if (citouImagem) {
      sobra.forEach((im) => { avisos.push(rot + ': a imagem "' + im.nome + '" não foi citada no doc e entrou no fim da matéria'); blocos.push(fazBloco(im)); });
    } else {
      // distribui ao longo do texto
      const pars = blocos.length;
      sobra.slice().reverse().forEach((im, k) => {
        const pos = Math.max(1, Math.round(pars * (sobra.length - k) / (sobra.length + 1)));
        blocos.splice(pos, 0, fazBloco(im));
      });
    }
  }

  const topoItem = {
    chave: base + 'top', rotulo: 'Título e linha fina',
    sig: hashCurto_([mat.chapeu, mat.titulo, mat.linhaFina, mat.autor].join('|')), atualizado: docAtualizado,
  };
  const capaItem = capa ? itemImg(capa, 'Imagem de capa', mat.legendaCapa) : null;
  // A matéria inteira é avaliada de uma vez só (os ajustes vêm como comentários em trechos)
  const partes = [topoItem].concat(capaItem ? [capaItem] : [], blocos.map((b) => b.item));
  const item = {
    chave: base + 'mat', rotulo: 'Matéria',
    sig: hashCurto_(partes.map((x) => x.sig).join('|')),
    atualizado: Math.max.apply(null, partes.map((x) => x.atualizado || 0)),
  };
  return {
    item,
    chapeu: mat.chapeu, titulo: mat.titulo, linhaFina: mat.linhaFina, autor: mat.autor,
    topo: { item: topoItem },
    capa: capa ? { img: capa.idx, legenda: mat.legendaCapa, item: capaItem } : null,
    blocos,
  };
}

// ------------------------------------------------------------
//  TIPOS DE DOC ACEITOS: Google Docs, Word (.docx), .txt e atalhos
// ------------------------------------------------------------

function ehDocDeTexto_(f) {
  const mime = f.getMimeType();
  if (mime === MimeType.GOOGLE_DOCS || mime === 'text/plain' || /wordprocessingml/.test(mime) || /\.docx$/i.test(f.getName())) return true;
  if (mime === 'application/vnd.google-apps.shortcut') {
    try { return f.getTargetMimeType() === MimeType.GOOGLE_DOCS; } catch (e) { return false; }
  }
  return false;
}

/** Texto de um Google Doc, incluindo todas as abas (o getBody() sozinho lê só a primeira). */
function textoDoGoogleDoc_(d) {
  try {
    if (typeof d.getTabs === 'function') {
      const partes = [];
      const visitar = (abas) => abas.forEach((aba) => {
        try { partes.push(aba.asDocumentTab().getBody().getText()); } catch (e) { /* aba sem texto */ }
        try { visitar(aba.getChildTabs()); } catch (e) { /* sem subabas */ }
      });
      visitar(d.getTabs());
      const t = partes.filter((x) => x && x.trim()).join('\n\n');
      if (t.trim()) return t;
    }
  } catch (e) { /* versão sem abas: usa o corpo */ }
  return d.getBody().getText();
}

/** Nome das revistas, para os títulos das peças ("Feed · Vogue"). */
const NOME_DA_REVISTA = { vogue: 'Vogue', voguenoiva: 'Vogue Noiva', gq: 'GQ', glamour: 'Glamour', casavogue: 'Casa Vogue' };

/** Revista indicada pelo nome de uma pasta ("Vogue", "GQ", "Glamour", "Casa Vogue", "Vogue Noiva"); null se não houver. */
function revistaDaPasta_(nome) {
  const n = ' ' + semAcento_(nome).replace(/[^a-z0-9]+/g, ' ') + ' ';
  if (/ casa ?vogue /.test(n)) return 'casavogue';
  if (/ vogue ?noiva | noiva /.test(n)) return 'voguenoiva';
  if (/ glamour /.test(n)) return 'glamour';
  if (/ gq /.test(n)) return 'gq';
  if (/ vogue /.test(n)) return 'vogue';
  return null;
}

/** Atalho do Drive que aponta para uma pasta: devolve a pasta (ou null). */
function pastaDoAtalho_(f) {
  if (f.getMimeType() !== 'application/vnd.google-apps.shortcut') return null;
  try {
    if (f.getTargetMimeType() !== 'application/vnd.google-apps.folder') return null;
    return DriveApp.getFolderById(f.getTargetId());
  } catch (e) { return null; }
}

function alvoDoAtalho_(f) {
  if (f.getMimeType() !== 'application/vnd.google-apps.shortcut') return f;
  try { return DriveApp.getFileById(f.getTargetId()); } catch (e) { return f; }
}

/** Lê o texto de um arquivo Word (.docx) sem converter: um parágrafo por linha. */
function lerDocx_(blob) {
  const partes = Utilities.unzip(blob.setContentType('application/zip'));
  const doc = partes.find((b) => b.getName() === 'word/document.xml');
  if (!doc) return '';
  return doc.getDataAsString('UTF-8')
    .replace(/<w:tab\/>/g, '\t').replace(/<w:br[^>]*\/>/g, '\n')
    .replace(/<\/w:p>/g, '\n').replace(/<[^>]+>/g, '')
    .replace(/&lt;/g, '<').replace(/&gt;/g, '>').replace(/&quot;/g, '"').replace(/&apos;/g, "'").replace(/&amp;/g, '&');
}
/**
 * ============================================================
 *  Arquivo: WebApp.gs
 *  Página do cliente (doGet), imagens sob demanda, gravação das
 *  respostas, resumo, e-mail e detecção de alterações.
 * ============================================================
 */

/** Abre a página de aprovação: ...?p=TOKEN  (&preview=1 para prévia, &print=1 para impressão) */
/**
 * Entrada do Web App.
 * - Link direto (script.google.com/...?p=TOKEN): devolve a página.
 * - Página externa (GitHub): pede com api=pagina e recebe a página pronta em JSON,
 *   sem depender da conta Google do cliente.
 */
let BASE_EXTERNA_ = '';
function doGet(e) {
  // Cópia dos parâmetros (não mexe no objeto do Google)
  const p = Object.assign({}, (e && e.parameter) || {});
  // Link curto próprio: descobre o código da linha.
  // (O link do GitHub usa ?c=…, mas "c" é reservado pelo Google; para cá ele chega como "curto".)
  if (!p.p && p.curto) {
    try { p.p = tokenPeloCurto_(p.curto); } catch (err) { console.error('Link curto "' + p.curto + '": ' + err); }
  }
  const e2 = { parameter: p };
  if (p.api !== 'pagina') return paginaHtml_(e2);
  if (/^https:\/\/[^\s"'<>]+$/.test(String(p.base || ''))) BASE_EXTERNA_ = String(p.base);
  let out;
  try {
    out = paginaHtml_(e2);
  } catch (err) {
    // Em vez de uma falha muda, a página mostra o motivo (ajuda a equipe a corrigir)
    console.error('Página externa: ' + ((err && err.stack) || err));
    out = paginaIndisponivel_('Não foi possível abrir o material agora. (Detalhe para a equipe: ' + String((err && err.message) || err).slice(0, 200) + ')');
  }
  return ContentService.createTextOutput(JSON.stringify({ titulo: out.getTitle(), html: out.getContent() }))
    .setMimeType(ContentService.MimeType.JSON);
}

/**
 * Chamadas da página externa (as mesmas que a página faz com google.script.run).
 * Só estas funções podem ser chamadas de fora.
 */
function doPost(e) {
  let saida;
  try {
    const req = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const PERMITIDAS = { obterImagem, obterImagens, enviarResposta, enviarFoto, obterVideoParte, guardarRascunho, registrarTentativa };
    const fn = PERMITIDAS[req.fn];
    if (!fn) throw new Error('Ação não permitida.');
    saida = { ok: true, valor: fn.apply(null, Array.isArray(req.args) ? req.args : []) };
  } catch (err) {
    saida = { ok: false, erro: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(saida)).setMimeType(ContentService.MimeType.JSON);
}

function paginaHtml_(e) {
  const p = (e && e.parameter) || {};
  const token = String(p.p || '').trim();
  const ctx = projetoPorToken_(token);
  if (!ctx || !ctx.ativo) return paginaIndisponivel_();

  let est;
  try {
    est = montarEstrutura_(ctx.pastaId);
  } catch (err) {
    console.error(err);
    return paginaIndisponivel_('Não foi possível carregar o material agora. Tente de novo em alguns minutos.');
  }
  if (est.fatal) return paginaIndisponivel_('O material está sendo ajustado pela equipe. Tente de novo mais tarde.');

  const previa = p.preview === '1';
  const impressao = p.print === '1';
  const estado = lerEstado_(token);
  if (!previa && !impressao) {
    try {
      registrarVisualizacao_(ctx);
      detectarAlteracoes_(ctx, est, estado);
    } catch (err) {
      console.error(err);
    }
  }

  try { CacheService.getScriptCache().put('imgs:' + token, JSON.stringify(est.imagens.map((i) => [i.id, i.atualizado])), 21600); } catch (e) { /* lista grande demais: as imagens usam a estrutura */ }
  const dados = dadosParaPagina_(ctx, est, estado, previa);
  const tpl = HtmlService.createTemplate(impressao ? HTML_IMPRESSAO : HTML_PAGINA);
  tpl.dadosJson = JSON.stringify(dados)
    .replace(/</g, '\\u003c').split(String.fromCharCode(0x2028)).join('\\u2028').split(String.fromCharCode(0x2029)).join('\\u2029');
  return tpl.evaluate()
    .setTitle([ctx.cliente, ctx.acao].filter(String).join(' – ') || 'Aprovação')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover');
}

function paginaIndisponivel_(msg) {
  const tpl = HtmlService.createTemplate(HTML_INDISPONIVEL);
  tpl.mensagem = msg || 'Este link de aprovação não está mais disponível.';
  tpl.topo = textoTopo_();
  tpl.versao = VERSAO_SISTEMA;
  return tpl.evaluate()
    .setTitle('Link indisponível')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/** Encontra o projeto pelo token (com cache de 60 s para as chamadas de imagem). */
function projetoPorToken_(token) {
  if (!/^[a-f0-9]{64}$/.test(token)) return null;
  const sh = abaProjetos_();
  const m = mapaColunas_(sh);
  if (!m['Token'] || sh.getLastRow() < 2) return null;
  const f = sh.getRange(2, m['Token'], sh.getLastRow() - 1, 1).createTextFinder(token).matchEntireCell(true).findNext();
  if (!f) return null;
  return lerLinha_(sh, f.getRow());
}

function projetoLeve_(token) {
  const c = CacheService.getScriptCache();
  const k = 'tok:' + token;
  const salvo = c.get(k);
  if (salvo) return JSON.parse(salvo);
  const ctx = projetoPorToken_(token);
  const leve = ctx ? { ativo: ctx.ativo, pastaId: ctx.pastaId } : { ativo: false };
  c.put(k, JSON.stringify(leve), 600);
  return leve;
}

/** Prepara os dados que vão para a página (sem IDs do Drive). */
function dadosParaPagina_(ctx, est, estado, previa) {
  const fmtItem = (item) => {
    if (!item) return null;
    const out = { chave: item.chave, rotulo: item.rotulo, anterior: null, alterado: null, antes: null };
    const r = estado.items[item.chave];
    if (r && r.sig === item.sig) {
      out.anterior = { d: r.d, c: r.c || '', trechos: r.trechos || [], anexos: r.anexos || [], em: fmtCurto_(r.at) };
    } else if (r) {
      out.alterado = fmtCurto_(Math.max(item.atualizado, r.at)) || 'agora';
      out.antes = { d: r.d, c: r.c || '', trechos: r.trechos || [], anexos: r.anexos || [] };
    } else if (estado.respondidoEm && item.atualizado > estado.respondidoEm) {
      out.alterado = fmtCurto_(item.atualizado); // tela nova depois da resposta
    }
    return out;
  };
  let url = '';
  try { url = urlWebApp_(); } catch (e) { url = ScriptApp.getService().getUrl(); }
  return {
    token: ctx.token,
    topo: textoTopo_(),
    reset: estado.reset || 0,
    previa,
    printUrl: (BASE_EXTERNA_ ? BASE_EXTERNA_ + '&' : url + '?') + 'p=' + ctx.token + '&print=1',
    projeto: {
      cliente: ctx.cliente, acao: ctx.acao, versao: ctx.versao, perfil: ctx.perfil, perfil2: ctx.perfil2, perfil3: ctx.perfil3, parceria: ctx.parceria, collab: ctx.collab, revista: ctx.revista,
      prazo: fmtDataHora_(ctx.prazo), veiculacao: fmtData_(ctx.veiculacao), mudou: ctx.mudou,
      responsavel: ctx.responsavel,
    },
    sistema: VERSAO_SISTEMA,
    atualizado: est.atualizado ? Utilities.formatDate(new Date(est.atualizado), fusoHorario_(), "dd/MM/yyyy 'às' HH'h'mm") : '',
    logo: est.logo,
    pecas: est.pecas.map((p) => ({
      num: p.num, tipo: p.tipo, tipoNome: p.tipoNome, titulo: p.titulo, fotos: !!p.fotos, revista: p.revista || null,
      telas: p.telas.map((t) => ({ img: t.img, rotulo: t.rotulo, texto: t.texto, link: t.link, linkTexto: t.linkTexto, videoUrl: t.videoUrl, videoAuto: t.videoIdx != null ? t.videoIdx : null, item: fmtItem(t.item) })),
      post: p.post ? Object.assign({}, p.post, { item: fmtItem(p.post.item), videoId: undefined }) : null,
      site: p.site ? Object.assign({}, p.site, {
        docId: undefined,
        item: fmtItem(p.site.item),
        topo: { item: fmtItem(p.site.topo.item) },
        capa: p.site.capa ? Object.assign({}, p.site.capa, { item: fmtItem(p.site.capa.item) }) : null,
        blocos: p.site.blocos.map((b) => Object.assign({}, b, { item: fmtItem(b.item) })),
      }) : null,
    })),
  };
}

// ------------------------------------------------------------
//  IMAGENS (chamado pela página via google.script.run)
// ------------------------------------------------------------

/** Lista de imagens da página aberta (guardada ao abrir); sem ela, lê a estrutura do projeto. */
function imagensDoLink_(token) {
  const ctx = projetoLeve_(String(token || ''));
  if (!ctx.ativo) throw new Error('Este link de aprovação não está mais disponível.');
  const salvo = CacheService.getScriptCache().get('imgs:' + token);
  if (salvo) return JSON.parse(salvo).map((x) => ({ id: x[0], atualizado: x[1] }));
  return montarEstrutura_(ctx.pastaId).imagens;
}

const TAM_IMAGEM = 1200; // px do lado maior (nítido no celular e no computador, e bem mais leve que 1600)

function chaveImagem_(img) { return 'img4:' + img.id + ':' + img.atualizado; }

/** Devolve a imagem n.º idx do projeto, já reduzida, como data URI. */
function obterImagem(token, idx) {
  const img = imagensDoLink_(token)[Number(idx)];
  if (!img) throw new Error('Imagem não encontrada. Recarregue a página.');
  const salvo = cacheLerGrande_(chaveImagem_(img));
  if (salvo) return salvo;
  const dataUri = baixarImagemReduzida_(img.id);
  cacheGravarGrande_(chaveImagem_(img), dataUri, 21600); // 6 horas
  return dataUri;
}

/**
 * Várias imagens de uma vez (a página pede em lotes): { idx: { src } | { erro } }.
 * As que não estão no cache são baixadas em paralelo.
 */
function obterImagens(token, idxs) {
  const lista = imagensDoLink_(token);
  const out = {};
  const faltam = [];
  (Array.isArray(idxs) ? idxs : []).slice(0, 8).forEach((i) => {
    const img = lista[Number(i)];
    if (!img) { out[i] = { erro: 'Imagem não encontrada. Recarregue a página.' }; return; }
    const salvo = cacheLerGrande_(chaveImagem_(img));
    if (salvo) out[i] = { src: salvo }; else faltam.push({ i, img });
  });
  if (!faltam.length) return out;
  const auth = { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() };
  // 1) links das miniaturas, em paralelo
  let metas = [];
  try {
    metas = UrlFetchApp.fetchAll(faltam.map((x) => ({
      url: 'https://www.googleapis.com/drive/v3/files/' + encodeURIComponent(x.img.id) + '?fields=thumbnailLink&supportsAllDrives=true',
      headers: auth, muteHttpExceptions: true,
    })));
  } catch (e) { metas = []; }
  const links = faltam.map((x, k) => {
    try {
      const r = metas[k];
      if (r && r.getResponseCode() === 200) {
        const t = JSON.parse(r.getContentText()).thumbnailLink;
        if (t) return t.replace(/=s\d+[^/]*$/, '=s' + TAM_IMAGEM);
      }
    } catch (e) { /* segue para o plano B */ }
    return null;
  });
  // 2) as miniaturas, em paralelo
  const comLink = faltam.map((x, k) => k).filter((k) => links[k]);
  let fotos = [];
  try {
    fotos = UrlFetchApp.fetchAll(comLink.map((k) => ({ url: links[k], headers: auth, muteHttpExceptions: true })));
  } catch (e) { fotos = []; }
  const prontas = {};
  comLink.forEach((k, n) => {
    const r = fotos[n];
    if (r && r.getResponseCode() === 200) {
      const b = r.getBlob();
      prontas[k] = 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
    }
  });
  // 3) grava no cache; o que falhou tenta do jeito antigo, uma a uma
  faltam.forEach((x, k) => {
    try {
      const src = prontas[k] || baixarImagemReduzida_(x.img.id);
      cacheGravarGrande_(chaveImagem_(x.img), src, 21600);
      out[x.i] = { src };
    } catch (e) {
      out[x.i] = { erro: String((e && e.message) || e) };
    }
  });
  return out;
}

function baixarImagemReduzida_(id) {
  try {
    const meta = Drive.Files.get(id, { fields: 'thumbnailLink', supportsAllDrives: true });
    if (meta && meta.thumbnailLink) {
      const url = meta.thumbnailLink.replace(/=s\d+[^/]*$/, '=s' + TAM_IMAGEM);
      const r = UrlFetchApp.fetch(url, {
        headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() },
        muteHttpExceptions: true,
      });
      if (r.getResponseCode() === 200) {
        const b = r.getBlob();
        return 'data:' + (b.getContentType() || 'image/jpeg') + ';base64,' + Utilities.base64Encode(b.getBytes());
      }
    }
  } catch (err) {
    console.warn('Miniatura indisponível para ' + id + ': ' + err);
  }
  // Sem miniatura (arquivo recém-enviado, por exemplo): usa o original, se não for enorme
  const f = DriveApp.getFileById(id);
  if (/^video\//.test(f.getMimeType())) throw new Error('A miniatura do vídeo ainda está sendo gerada pelo Drive. Tente de novo em alguns minutos.');
  if (f.getSize() > 6 * 1024 * 1024) throw new Error('Imagem ainda sendo processada pelo Drive. Tente de novo em instantes.');
  const b = f.getBlob();
  return 'data:' + b.getContentType() + ';base64,' + Utilities.base64Encode(b.getBytes());
}

// ------------------------------------------------------------
//  STATUS
// ------------------------------------------------------------

function registrarVisualizacao_(ctx) {
  if (statusEh_(ctx.status, 'AGUARDANDO')) {
    escrever_(ctx.sh, ctx.row, ctx.m, 'Status', STATUS.VISUALIZADO + ' – ' + fmtCurto_(new Date()));
  }
}

/** Calcula o status a partir das respostas guardadas e do conteúdo atual. */
function calcularStatus_(est, estado) {
  let alterado = false, ajuste = false, faltam = 0;
  listarItens_(est).forEach((it) => {
    const r = estado.items[it.chave];
    if (!r) {
      if (estado.respondidoEm && it.atualizado > estado.respondidoEm) alterado = true;
      faltam++;
      return;
    }
    if (r.sig !== it.sig) { alterado = true; return; }
    if (r.d === 'ajuste') ajuste = true;
  });
  if (alterado) return STATUS.ALTERADO;
  if (ajuste) return STATUS.AJUSTES;
  if (!faltam) return STATUS.APROVADO;
  return STATUS.PARCIAL;
}

/** Se algo mudou no Drive depois da resposta, muda o status. Devolve true se mudou. */
function detectarAlteracoes_(ctx, est, estado) {
  if (!estado.respondidoEm) return false;
  if (statusEh_(ctx.status, 'ENCERRADO') || statusEh_(ctx.status, 'ALTERADO')) return false;
  if (calcularStatus_(est, estado) !== STATUS.ALTERADO) return false;
  escrever_(ctx.sh, ctx.row, ctx.m, 'Status', STATUS.ALTERADO);
  return true;
}

// ------------------------------------------------------------
//  RESPOSTA DO CLIENTE (chamado pela página via google.script.run)
// ------------------------------------------------------------

/**
 * payload = { nome: 'Maria', respostas: [{ chave, d: 'ok'|'ajuste', c: 'comentário' }] }
 * Devolve { resumoHtml, resumoTexto, whatsUrl }.
 */
function enviarResposta(token, payload) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const ctx = projetoPorToken_(String(token || ''));
    if (!ctx || !ctx.ativo) throw new Error('Este link de aprovação não está mais disponível.');
    const nome = String((payload && payload.nome) || '').trim().slice(0, 80);
    if (!nome) throw new Error('Preencha o seu nome antes de enviar.');

    const est = montarEstrutura_(ctx.pastaId);
    const itens = {};
    listarItens_(est).forEach((it) => { itens[it.chave] = it; });

    const estado = lerEstado_(token);
    const antes = JSON.parse(JSON.stringify(estado.items || {})); // para reconhecer envio repetido
    const agora = Date.now();
    const linhas = [];
    const enviados = []; // o que chegou neste envio (vai para o documento anexo do e-mail)
    ((payload && payload.respostas) || []).slice(0, 500).forEach((r) => {
      const it = itens[r && r.chave];
      if (!it) return;
      const d = r.d === 'ok' ? 'ok' : 'ajuste';
      const c = d === 'ajuste' ? String(r.c || '').trim().slice(0, 700) : '';
      const trechos = d === 'ajuste' ? ((Array.isArray(r.trechos) ? r.trechos : []).slice(0, 40)
        .map((x) => ({ t: String((x && x.t) || '').trim().slice(0, 600), c: String((x && x.c) || '').trim().slice(0, 700) }))
        .filter((x) => x.t && x.c)) : [];
      const anexos = d === 'ajuste' ? (Array.isArray(r.anexos) ? r.anexos : []).slice(0, 20).map((x) => String(x).slice(0, 200)) : [];
      estado.items[it.chave] = { d, c, trechos, anexos, sig: it.sig, at: agora, nome };
      enviados.push({ it, d, c, trechos, anexos });
      const base = {
        'Data/hora': new Date(agora), 'Cliente': ctx.cliente, 'Ação': ctx.acao, 'Versão': ctx.versao, 'Respondido por': nome,
        'Peça': 'Peça ' + it.peca.num + ' – ' + it.peca.tipoNome, 'Tela/card': it.rotulo,
        'Arquivo modificado em': it.atualizado ? new Date(it.atualizado) : '', 'Chave': it.chave, 'Token': token,
      };
      if (d === 'ok' || c || anexos.length || !trechos.length) {
        linhas.push(Object.assign({}, base, { 'Decisão': d === 'ok' ? '✅ Aprovado' : '✏️ Ajuste', 'Comentário': textoSeguro_(c), 'Fotos enviadas': anexos.join('\n') }));
      }
      trechos.forEach((x) => {
        linhas.push(Object.assign({}, base, { 'Decisão': '✏️ Ajuste no trecho', 'Trecho comentado': textoSeguro_(x.t), 'Comentário': textoSeguro_(x.c) }));
      });
    });
    if (!linhas.length) throw new Error('Nenhuma avaliação para enviar. Marque ✅ ou ✏️ nas telas.');
    // Envio repetido (clique duplo, internet lenta, página reenviando): o mesmo conteúdo que acabou de chegar
    // não grava de novo, não gera outro doc e não manda outro e-mail. Envios diferentes (ex.: parciais) seguem normais.
    const igual = (a, b) => JSON.stringify(a) === JSON.stringify(b);
    const repetido = estado.respondidoEm && (agora - estado.respondidoEm) < 10 * 60 * 1000 && enviados.every((x) => {
      const a = antes[x.it.chave];
      return a && a.sig === x.it.sig && a.d === x.d && a.c === x.c && igual(a.trechos || [], x.trechos) && igual(a.anexos || [], x.anexos);
    });
    if (repetido) {
      return estado.ultimoRetorno || { resumoHtml: '<p>Sua resposta já tinha sido recebida. Obrigado!</p>', resumoTexto: '', whatsUrl: '' };
    }
    // Só aceita o envio com todas as telas avaliadas
    const faltando = listarItens_(est).filter((it) => {
      const r = estado.items[it.chave];
      return !r || r.sig !== it.sig;
    });
    const parcial = !!(payload && payload.parcial) && faltando.length > 0;
    if (faltando.length && !parcial) {
      throw new Error('Para enviar, avalie todas as telas. Falta' + (faltando.length > 1 ? 'm ' : ' ') + faltando.length + '. Recarregue a página se o material foi atualizado.');
    }

    estado.respondidoEm = agora;
    estado.nome = nome;
    estado.rascunho = null;   // enviado: o rascunho deixa de valer
    estado.tentativa = null;
    salvarEstado_(token, estado);
    try { removerRascunhoDasRespostas_(token); } catch (e) { console.error('Rascunho não removido: ' + e); }

    const shR = planilha_().getSheetByName(ABA_RESPOSTAS);
    if (shR) {
      // Grava pelo nome das colunas (funciona mesmo se a ordem mudar)
      const mR = mapaColunas_(shR);
      const largura = Math.max(shR.getLastColumn(), 1);
      const matriz = linhas.map((o) => {
        const linha = new Array(largura).fill('');
        if (!mR['Trecho comentado'] && o['Trecho comentado']) o['Comentário'] = '“' + o['Trecho comentado'] + '” → ' + o['Comentário'];
        Object.keys(o).forEach((k) => { if (mR[k]) linha[mR[k] - 1] = o[k]; });
        return linha;
      });
      // As respostas mais novas entram no topo (logo abaixo do cabeçalho)
      shR.insertRowsAfter(1, matriz.length);
      const novas = shR.getRange(2, 1, matriz.length, largura);
      novas.setFontWeight('normal').setFontColor('#000000').setBackground(null).setWrap(true).setVerticalAlignment('top');
      novas.setValues(matriz);
      ['Data/hora', 'Arquivo modificado em'].forEach((c) => { if (mR[c]) shR.getRange(2, mR[c], matriz.length, 1).setNumberFormat('dd/mm/yyyy hh:mm'); });
    }

    const resumo = montarResumo_(ctx, est, estado, nome);
    const status = calcularStatus_(est, estado);
    escrever_(ctx.sh, ctx.row, ctx.m, 'Status', status);

    // Doc de ajustes do projeto, salvo no Drive (pasta "Respostas dos clientes", ao lado da planilha)
    const envio = { est, enviados, nome, agora, faltando: parcial ? faltando : [] };
    let docUrl = '';
    try {
      docUrl = registrarNoDocDeAjustes_(ctx, token, estado, status, envio);
    } catch (e) {
      console.error('Doc de ajustes não gravado: ' + e);
    }
    try { envio.docx = gerarDocxDaResposta_(ctx, status, envio); } catch (e) { console.error('Word não gerado: ' + e); }
    if (!docUrl && envio.docx) {
      let pasta = null;
      try { pasta = pastaAjustes_(ctx.pastaId); } catch (e) { try { pasta = pastaRespostas_(); } catch (e2) { /* sem pasta */ } }
      try { if (pasta) docUrl = pasta.createFile(envio.docx.copyBlob().setName(envio.docx.getName())).getUrl(); } catch (e) { console.error('Word não salvo no Drive: ' + e); }
    }
    envio.docUrl = docUrl;

    estado.ultimaLinha = fmtCurto_(new Date(agora)) + ' · ' + nome + ': ' + resumo.contagem;
    estado.docUrl = docUrl || estado.docUrl || '';
    salvarEstado_(token, estado);
    atualizarUltimaResposta_(ctx, estado);

    enviarEmail_(ctx, resumo, status, envio);

    let whatsUrl = '';
    const dig = ctx.whats.replace(/\D/g, '');
    if (dig.length >= 10) whatsUrl = 'https://wa.me/' + (dig.length <= 11 ? '55' + dig : dig) + '?text=' + encodeURIComponent(resumo.whats);
    try {
      estado.ultimoRetorno = { resumoHtml: String(resumo.html || '').slice(0, 20000), resumoTexto: '', whatsUrl };
      salvarEstado_(token, estado);
    } catch (e) { console.error('Retorno não guardado: ' + e); }
    return { resumoHtml: resumo.html, resumoTexto: resumo.texto, whatsUrl };
  } catch (err) {
    // O envio chegou mas foi recusado: fica anotado na planilha (coluna "Última resposta")
    try { anotarTentativa_(String(token || ''), 'o envio foi recusado (' + ((err && err.message) || err) + ')'); } catch (e2) { /* ignora */ }
    throw err;
  } finally {
    lock.releaseLock();
  }
}

// ------------------------------------------------------------
//  RASCUNHO E TENTATIVAS (para a equipe ver o que o cliente fez, mesmo sem enviar)
// ------------------------------------------------------------

/** Limpa uma avaliação vinda da página (mesmas regras do envio). */
function limparAvaliacao_(r) {
  const d = r.d === 'ok' ? 'ok' : 'ajuste';
  const c = d === 'ajuste' ? String(r.c || '').trim().slice(0, 700) : '';
  const trechos = d === 'ajuste' ? ((Array.isArray(r.trechos) ? r.trechos : []).slice(0, 40)
    .map((x) => ({ t: String((x && x.t) || '').trim().slice(0, 600), c: String((x && x.c) || '').trim().slice(0, 700) }))
    .filter((x) => x.t && x.c)) : [];
  const anexos = d === 'ajuste' ? (Array.isArray(r.anexos) ? r.anexos : []).slice(0, 20).map((x) => String(x).slice(0, 200)) : [];
  return { d, c, trechos, anexos };
}

/**
 * Rascunho: a página vai salvando enquanto o cliente avalia (sem esperar o "Enviar resposta").
 * Aparece na coluna "Última resposta" e, item por item, na aba Respostas (em cinza, marcado "📝 Rascunho").
 */
function guardarRascunho(token, payload) {
  token = String(token || '');
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false };
  try {
    const ctx = projetoPorToken_(token);
    if (!ctx || !ctx.ativo) return { ok: false };
    const est = montarEstrutura_(ctx.pastaId);
    const itens = {};
    listarItens_(est).forEach((it) => { itens[it.chave] = it; });
    const estado = lerEstado_(token);
    const nome = String((payload && payload.nome) || '').trim().slice(0, 80);
    const agora = Date.now();
    const lista = [];
    ((payload && payload.respostas) || []).slice(0, 500).forEach((r) => {
      const it = itens[r && r.chave];
      if (!it || (r.d !== 'ok' && r.d !== 'ajuste')) return;
      const x = limparAvaliacao_(r);
      // igual ao que já foi enviado? não é rascunho
      const env = estado.items[it.chave];
      if (env && env.sig === it.sig && JSON.stringify([env.d, env.c, env.trechos, env.anexos]) === JSON.stringify([x.d, x.c, x.trechos, x.anexos])) return;
      lista.push(Object.assign({ it }, x));
    });
    estado.rascunho = lista.length ? {
      em: agora, nome, n: lista.length, aj: lista.filter((x) => x.d === 'ajuste').length,
    } : null;
    salvarEstado_(token, estado);
    removerRascunhoDasRespostas_(token);
    if (lista.length) {
      const linhas = [];
      lista.forEach((x) => {
        const base = {
          'Data/hora': new Date(agora), 'Cliente': ctx.cliente, 'Ação': ctx.acao, 'Respondido por': nome || '(sem nome ainda)',
          'Peça': 'Peça ' + x.it.peca.num + ' – ' + x.it.peca.tipoNome, 'Tela/card': x.it.rotulo,
          'Arquivo modificado em': x.it.atualizado ? new Date(x.it.atualizado) : '', 'Chave': x.it.chave, 'Token': token,
        };
        const pre = '📝 Rascunho (não enviado) – ';
        if (x.d === 'ok' || x.c || x.anexos.length || !x.trechos.length) {
          linhas.push(Object.assign({}, base, { 'Decisão': pre + (x.d === 'ok' ? '✅ Aprovado' : '✏️ Ajuste'), 'Comentário': textoSeguro_(x.c), 'Fotos enviadas': x.anexos.join('\n') }));
        }
        x.trechos.forEach((t) => {
          linhas.push(Object.assign({}, base, { 'Decisão': pre + '✏️ Ajuste no trecho', 'Trecho comentado': textoSeguro_(t.t), 'Comentário': textoSeguro_(t.c) }));
        });
      });
      inserirNasRespostas_(linhas, true);
    }
    atualizarUltimaResposta_(ctx, estado);
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

/** A página avisa quando o cliente tentou enviar e algo impediu (faltou tela, nome, comentário…). */
function registrarTentativa(token, motivo) {
  const lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false };
  try {
    anotarTentativa_(String(token || ''), String(motivo || '').slice(0, 300));
    return { ok: true };
  } finally {
    lock.releaseLock();
  }
}

function anotarTentativa_(token, motivo) {
  const ctx = projetoPorToken_(token);
  if (!ctx || !ctx.ativo) return;
  const estado = lerEstado_(token);
  estado.tentativa = { em: Date.now(), motivo: String(motivo || '').slice(0, 300) };
  salvarEstado_(token, estado);
  atualizarUltimaResposta_(ctx, estado);
}

/** Coluna "Última resposta": resposta enviada (com link do doc) + rascunho não enviado + tentativa com problema. */
function atualizarUltimaResposta_(ctx, estado) {
  if (!ctx.m['Última resposta']) return;
  const cel = ctx.sh.getRange(ctx.row, ctx.m['Última resposta']);
  if (!estado.ultimaLinha) {
    // linhas antigas: aproveita o que já estava escrito na célula
    const atual = String(cel.getValue() || '').split('\n').filter((l) => l && !/^(📝|⚠️)/.test(l)).join(' ');
    if (atual) {
      estado.ultimaLinha = atual.replace(/ · 📄 abrir doc$/, '');
      try { estado.docUrl = estado.docUrl || cel.getRichTextValue().getLinkUrl() || ''; } catch (e) { /* sem link */ }
    }
  }
  const partes = [];
  let fimLink = 0;
  if (estado.ultimaLinha) {
    partes.push(estado.ultimaLinha + (estado.docUrl ? ' · 📄 abrir doc' : ''));
    fimLink = partes[0].length;
  }
  const rz = estado.rascunho;
  if (rz && (!estado.respondidoEm || rz.em > estado.respondidoEm)) {
    partes.push('📝 Rascunho' + (rz.nome ? ' de ' + rz.nome : '') + ' (' + fmtCurto_(new Date(rz.em)) + '): ' + rz.n + ' avaliada' + (rz.n > 1 ? 's' : '') +
      (rz.aj ? ', ' + rz.aj + ' com ajuste' : '') + ' – ainda NÃO enviado');
  }
  const tt = estado.tentativa;
  if (tt && (!estado.respondidoEm || tt.em > estado.respondidoEm)) {
    partes.push('⚠️ Tentou enviar (' + fmtCurto_(new Date(tt.em)) + '): ' + tt.motivo);
  }
  const txt = partes.join('\n');
  if (!txt) { cel.setValue(''); return; }
  const rt = SpreadsheetApp.newRichTextValue().setText(txt);
  if (estado.docUrl && fimLink) rt.setLinkUrl(0, fimLink, estado.docUrl);
  cel.setRichTextValue(rt.build());
}

/** Insere linhas no topo da aba Respostas (rascunho em cinza e itálico). */
function inserirNasRespostas_(linhas, rascunho) {
  const shR = planilha_().getSheetByName(ABA_RESPOSTAS);
  if (!shR || !linhas.length) return;
  const mR = mapaColunas_(shR);
  const largura = Math.max(shR.getLastColumn(), 1);
  const matriz = linhas.map((o) => {
    const linha = new Array(largura).fill('');
    if (!mR['Trecho comentado'] && o['Trecho comentado']) o['Comentário'] = '“' + o['Trecho comentado'] + '” → ' + o['Comentário'];
    Object.keys(o).forEach((k) => { if (mR[k]) linha[mR[k] - 1] = o[k]; });
    return linha;
  });
  shR.insertRowsAfter(1, matriz.length);
  const novas = shR.getRange(2, 1, matriz.length, largura);
  novas.setFontWeight('normal').setFontColor(rascunho ? '#8A8A8A' : '#000000').setFontStyle(rascunho ? 'italic' : 'normal')
    .setBackground(null).setWrap(true).setVerticalAlignment('top');
  novas.setValues(matriz);
  ['Data/hora', 'Arquivo modificado em'].forEach((c) => { if (mR[c]) shR.getRange(2, mR[c], matriz.length, 1).setNumberFormat('dd/mm/yyyy hh:mm'); });
}

/** Tira da aba Respostas as linhas de rascunho deste link (antes de gravar um rascunho novo ou a resposta final). */
function removerRascunhoDasRespostas_(token) {
  const shR = planilha_().getSheetByName(ABA_RESPOSTAS);
  if (!shR || shR.getLastRow() < 2) return;
  const mR = mapaColunas_(shR);
  if (!mR['Token'] || !mR['Decisão']) return;
  const n = shR.getLastRow() - 1;
  const toks = shR.getRange(2, mR['Token'], n, 1).getValues();
  const decs = shR.getRange(2, mR['Decisão'], n, 1).getValues();
  const apagar = [];
  for (let i = 0; i < n; i++) if (toks[i][0] === token && String(decs[i][0]).indexOf('📝') === 0) apagar.push(i + 2);
  // de baixo para cima, em blocos seguidos
  let k = apagar.length - 1;
  while (k >= 0) {
    const fim = apagar[k];
    let ini = fim;
    while (k - 1 >= 0 && apagar[k - 1] === ini - 1) { ini--; k--; }
    shR.deleteRows(ini, fim - ini + 1);
    k--;
  }
}

/** "telas 1, 2 e 4" a partir dos rótulos. */
function listarRotulos_(itens) {
  const nums = {}, outros = [];
  itens.forEach((it) => {
    const m = it.rotulo.match(/^(Tela|Card|Parágrafo|Imagem)\s+(\d+)$/);
    if (m) (nums[m[1]] = nums[m[1]] || []).push(m[2]);
    else outros.push(it.rotulo.toLowerCase());
  });
  const partes = Object.keys(nums).map((k) => {
    const lista = nums[k];
    const plural = { Tela: 'telas', Card: 'cards', 'Parágrafo': 'parágrafos', Imagem: 'imagens' }[k];
    const nomeLista = lista.length === 1 ? k.toLowerCase() : plural;
    return nomeLista + ' ' + (lista.length === 1 ? lista[0] : lista.slice(0, -1).join(', ') + ' e ' + lista[lista.length - 1]);
  });
  return partes.concat(outros).join(', ');
}

/** Monta o resumo no formato do briefing (texto, WhatsApp e HTML). */
function montarResumo_(ctx, est, estado, nome) {
  const titulo = 'Aprovação – ' + (ctx.acao || ctx.cliente) + (ctx.versao ? ' (' + ctx.versao + ')' : '');
  const pecas = [];
  let nOk = 0, nAj = 0, nFalta = 0;
  est.pecas.forEach((p) => {
    const its = listarItens_({ pecas: [p] });
    if (!its.length) return;
    const val = its.map((it) => {
      const r = estado.items[it.chave];
      return { it, r: r && r.sig === it.sig ? r : null };
    });
    const oks = val.filter((v) => v.r && v.r.d === 'ok');
    const ajs = val.filter((v) => v.r && v.r.d === 'ajuste');
    const falt = val.filter((v) => !v.r);
    nOk += oks.length; nAj += ajs.length; nFalta += falt.length;
    const partes = [];
    if (oks.length === its.length) {
      partes.push('✅ aprovado');
    } else {
      if (oks.length) partes.push('✅ ' + listarRotulos_(oks.map((v) => v.it)));
      ajs.forEach((v) => {
        const sub = [];
        if (v.r.c) sub.push('"' + v.r.c + '"');
        if ((v.r.anexos || []).length) sub.push('📎 ' + v.r.anexos.length + (v.r.anexos.length > 1 ? ' fotos enviadas' : ' foto enviada'));
        (v.r.trechos || []).forEach((x) => sub.push('“' + (x.t.length > 80 ? x.t.slice(0, 77) + '…' : x.t) + '” → ' + x.c));
        partes.push('✏️ ' + (its.length === 1 ? '' : v.it.rotulo + ': ') + sub.join('; '));
      });
      if (falt.length) partes.push('⏳ sem resposta: ' + listarRotulos_(falt.map((v) => v.it)));
    }
    pecas.push({ titulo: 'Peça ' + p.num + ' – ' + p.tipoNome, texto: partes.join(' · ') });
  });
  const cab = titulo + ' · Respondido por: ' + nome;
  const contagem = [nOk ? nOk + ' ✅' : '', nAj ? nAj + ' ✏️' : '', nFalta ? 'faltam ' + nFalta : ''].filter(String).join(' · ');
  return {
    contagem,
    texto: cab + '\n' + pecas.map((p) => p.titulo + ': ' + p.texto).join('\n'),
    whats: '*' + titulo + '* · Respondido por: ' + nome + '\n' + pecas.map((p) => '*' + p.titulo + ':* ' + p.texto).join('\n'),
    html: '<p><b>' + escHtml_(titulo) + '</b> · Respondido por: ' + escHtml_(nome) + '</p>' +
      pecas.map((p) => '<p><b>' + escHtml_(p.titulo) + ':</b> ' + escHtml_(p.texto) + '</p>').join(''),
  };
}

function enviarEmail_(ctx, resumo, status, envio) {
  // Aceita vários e-mails na mesma célula, separados por vírgula, ponto e vírgula, espaço ou quebra de linha
  const lista = String(ctx.email || '').split(/[\s,;]+/).map((x) => x.trim()).filter((x) => /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(x));
  const para = lista.filter((x, i) => lista.findIndex((y) => y.toLowerCase() === x.toLowerCase()) === i).join(',');
  if (!para) return;
  const url = planilha_().getUrl();
  const assunto = '[Aprovação] ' + [ctx.cliente, ctx.acao].filter(String).join(' – ') + (ctx.versao ? ' (' + ctx.versao + ')' : '') + ': ' + status + ((envio.faltando || []).length ? ' (resposta parcial)' : '');
  const doc = envio.docUrl;
  // O doc de ajustes vai SEMPRE anexado, em Word (.docx), montado pelo próprio sistema
  let anexo = envio.docx || null;
  if (!anexo) {
    try { anexo = gerarDocxDaResposta_(ctx, status, envio); } catch (e) { console.error('Word não gerado: ' + e); }
  }
  try {
    const curto =
      '<p><b>' + escHtml_(envio.nome) + '</b> respondeu a aprovação de <b>' + escHtml_([ctx.cliente, ctx.acao].filter(String).join(' – ')) + '</b>' + (ctx.versao ? ' (' + escHtml_(ctx.versao) + ')' : '') + '.</p>' +
      '<p><b>Status:</b> ' + escHtml_(status) + ' · ' + escHtml_(resumo.contagem) + '</p>' +
      ((envio.faltando || []).length ? '<p style="background:#E8F0FB;padding:8px 10px">⏳ <b>Resposta parcial:</b> o cliente enviou só uma parte. Ainda faltam ' + envio.faltando.length + ' ite' + (envio.faltando.length > 1 ? 'ns' : 'm') + ' (lista no doc). Quando ele mandar o resto, você recebe outro e-mail.</p>' : '') +
      (anexo ? '<p>📎 <b>Os ajustes estão no documento Word anexado</b> (' + escHtml_(anexo.getName()) + '), organizados por peça.</p>' : resumo.html) +
      (doc ? '<p style="margin:18px 0"><a href="' + escHtml_(doc) + '" style="background:#111;color:#fff;text-decoration:none;padding:10px 16px;border-radius:6px;font-weight:bold;display:inline-block">📄 Abrir o doc de ajustes no Drive</a></p>' : '') +
      (resumo.texto.indexOf('📎') >= 0 ? '<p>📎 As fotos enviadas pelo cliente estão na pasta <b>"Fotos enviadas pelo cliente"</b>, dentro da pasta do projeto no Drive.</p>' : '');
    const opcoes = {
      to: para,
      subject: assunto,
      name: 'Aprovações',
      body: envio.nome + ' respondeu. Status: ' + status + '.\n' + (anexo ? 'Os ajustes estão no documento Word anexado.' : resumo.texto) + (doc ? '\nDoc no Drive: ' + doc : '') + '\nPlanilha: ' + url,
      htmlBody: '<div style="font-family:Arial,sans-serif;font-size:14px;line-height:1.5;color:#111">' + curto +
        '<p style="margin-top:18px"><a href="' + escHtml_(url) + '">Abrir a planilha de aprovações</a> · ' +
        '<a href="' + escHtml_(ctx.linkAprovacao) + '">Abrir a página do cliente</a></p></div>',
    };
    if (anexo) opcoes.attachments = [anexo];
    MailApp.sendEmail(opcoes);
  } catch (err) {
    console.error('E-mail não enviado: ' + err);
  }
}

/**
 * Arquivo Word (.docx) do doc de ajustes, para anexar ao e-mail.
 * Tenta dois caminhos de exportação do Google; se os dois falharem, devolve null (o e-mail vai só com o link).
 */
function anexoDoDoc_(docUrl) {
  const id = (String(docUrl).match(/\/d\/([\w-]+)/) || [])[1];
  if (!id) return null;
  const nome = DriveApp.getFileById(id).getName().replace(/[\\/:*?"<>|]+/g, '').trim() || 'Ajustes';
  const DOCX = 'application/vnd.openxmlformats-officedocument.wordprocessingml.document';
  const caminhos = [
    'https://www.googleapis.com/drive/v3/files/' + id + '/export?mimeType=' + encodeURIComponent(DOCX),
    'https://docs.google.com/document/d/' + id + '/export?format=docx',
  ];
  for (let k = 0; k < caminhos.length; k++) {
    try {
      const r = UrlFetchApp.fetch(caminhos[k], { headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() }, muteHttpExceptions: true });
      if (r.getResponseCode() === 200 && r.getBlob().getBytes().length > 0) return r.getBlob().setName(nome + '.docx').setContentType(DOCX);
      console.error('Word não exportado (caminho ' + (k + 1) + ', ' + r.getResponseCode() + '): ' + r.getContentText().slice(0, 200));
    } catch (e) {
      console.error('Word não exportado (caminho ' + (k + 1) + '): ' + e);
    }
  }
  return null;
}

/**
 * Documento Word (.docx) desta resposta, montado pelo próprio sistema (sem Google Docs nem exportação).
 * Diagramado em tabelas: cabeçalho do projeto, resumo e uma tabela por peça (Tela | Decisão | Comentários).
 */
function gerarDocxDaResposta_(ctx, status, envio) {
  const esc = (t) => String(t == null ? '' : t).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const FONTE = '<w:rFonts w:ascii="Arial" w:hAnsi="Arial" w:cs="Arial"/>';
  const run = (t, o) => {
    o = o || {};
    const pr = FONTE + (o.b ? '<w:b/>' : '') + (o.i ? '<w:i/>' : '') + (o.caps ? '<w:caps/>' : '') +
      (o.esp ? '<w:spacing w:val="' + o.esp + '"/>' : '') + '<w:color w:val="' + (o.cor || '1A1A1A') + '"/>' +
      '<w:sz w:val="' + (o.tam || 20) + '"/><w:szCs w:val="' + (o.tam || 20) + '"/>';
    return String(t == null ? '' : t).split('\n').map((linha, k) => (k ? '<w:r><w:br/></w:r>' : '') +
      '<w:r><w:rPr>' + pr + '</w:rPr><w:t xml:space="preserve">' + esc(linha) + '</w:t></w:r>').join('');
  };
  const par = (runs, o) => {
    o = o || {};
    return '<w:p><w:pPr>' + (o.keep ? '<w:keepNext/>' : '') +
      '<w:spacing w:before="' + (o.antes || 0) + '" w:after="' + (o.depois == null ? 60 : o.depois) + '" w:line="264" w:lineRule="auto"/>' +
      (o.alinhar ? '<w:jc w:val="' + o.alinhar + '"/>' : '') + '</w:pPr>' + runs + '</w:p>';
  };
  const borda = (cor) => ['top', 'left', 'bottom', 'right', 'insideH', 'insideV']
    .map((l) => '<w:' + l + ' w:val="single" w:sz="4" w:space="0" w:color="' + cor + '"/>').join('');
  const celula = (larg, conteudo, o) => {
    o = o || {};
    return '<w:tc><w:tcPr><w:tcW w:w="' + larg + '" w:type="dxa"/>' + (o.fundo ? '<w:shd w:val="clear" w:color="auto" w:fill="' + o.fundo + '"/>' : '') +
      '<w:tcMar><w:top w:w="90" w:type="dxa"/><w:left w:w="120" w:type="dxa"/><w:bottom w:w="90" w:type="dxa"/><w:right w:w="120" w:type="dxa"/></w:tcMar>' +
      '<w:vAlign w:val="' + (o.meio ? 'center' : 'top') + '"/></w:tcPr>' + (conteudo || par('')) + '</w:tc>';
  };
  const tabela = (larguras, linhas, corBorda) => '<w:tbl><w:tblPr><w:tblW w:w="' + larguras.reduce((a, b) => a + b, 0) + '" w:type="dxa"/>' +
    '<w:tblBorders>' + borda(corBorda || 'D9D6D0') + '</w:tblBorders><w:tblLayout w:type="fixed"/></w:tblPr>' +
    '<w:tblGrid>' + larguras.map((l) => '<w:gridCol w:w="' + l + '"/>').join('') + '</w:tblGrid>' + linhas.join('') + '</w:tbl>';
  const linha = (celulas, cabecalho) => '<w:tr>' + (cabecalho ? '<w:trPr><w:tblHeader/><w:cantSplit/></w:trPr>' : '<w:trPr><w:cantSplit/></w:trPr>') + celulas.join('') + '</w:tr>';

  const quando = Utilities.formatDate(new Date(envio.agora), fusoHorario_(), "dd/MM/yyyy 'às' HH'h'mm");
  const cli = String(ctx.cliente || '').replace(/^@/, '');
  const projeto = [cli.charAt(0).toUpperCase() + cli.slice(1), ctx.acao].filter(String).join(' – ');
  const faltando = envio.faltando || [];
  const nOk = envio.enviados.filter((e) => e.d === 'ok').length;
  const nAj = envio.enviados.length - nOk;
  const LARG = 9638; // largura útil da página A4 com margens de 2 cm
  const T3 = Math.floor(LARG / 3);
  let x = '';

  // Cabeçalho
  x += par(run('Ajustes do cliente', { caps: true, b: true, cor: '8A8A8A', tam: 16, esp: 40 }), { depois: 40 });
  x += par(run(projeto, { b: true, tam: 40 }), { depois: 160 });
  const meta = (rot, val) => celula(T3, par(run(rot, { caps: true, b: true, cor: '8A8A8A', tam: 14, esp: 20 }), { depois: 20 }) + par(run(val, { b: true, tam: 20 }), { depois: 0 }), { fundo: 'F5F3EF' });
  x += tabela([T3, T3, LARG - 2 * T3], [linha([
    meta('Respondido por', envio.nome),
    meta('Data', quando),
    meta('Status', status + (faltando.length ? ' (parcial)' : '')),
  ])], 'F5F3EF');

  // Resumo
  const resumoTxt = [nOk ? nOk + ' aprovado' + (nOk > 1 ? 's' : '') : '', nAj ? nAj + ' com ajuste' : '', faltando.length ? faltando.length + ' ainda sem resposta' : '']
    .filter(String).join('   ·   ');
  x += par(run('Nesta resposta: ', { b: true, tam: 19 }) + run(resumoTxt, { tam: 19 }), { antes: 200, depois: 120 });

  // Uma tabela por peça
  const COLS = [1650, 1650, LARG - 3300];
  const cab = linha(['Tela', 'Decisão', 'Comentários'].map((t, k) => celula(COLS[k], par(run(t, { caps: true, b: true, cor: 'FFFFFF', tam: 15, esp: 20 }), { depois: 0 }), { fundo: '1A1A1A', meio: true })), true);
  envio.est.pecas.forEach((p) => {
    const daPeca = envio.enviados.filter((e) => e.it.peca.num === p.num);
    if (!daPeca.length) return;
    x += par(run('Peça ' + p.num + '  ·  ' + p.tipoNome, { b: true, tam: 26 }), { antes: 320, depois: 100, keep: true });
    const linhas = [cab];
    daPeca.forEach((e) => {
      const ok = e.d === 'ok';
      let com = '';
      if (e.c) com += par(run(e.c, { tam: 19 }), { depois: (e.trechos || []).length || (e.anexos || []).length ? 100 : 0 });
      (e.trechos || []).forEach((t, k) => {
        com += par(run('Trecho ' + (k + 1) + ': ', { b: true, cor: '8A3A00', tam: 17 }) + run('“' + t.t + '”', { i: true, cor: '555555', tam: 17 }), { depois: 20 });
        com += par(run('→ ' + t.c, { b: true, tam: 19 }), { depois: 100 });
      });
      (e.anexos || []).forEach((a) => { com += par(run('📎 Foto enviada: ' + a, { cor: '444444', tam: 17 }) + run('  (pasta "Fotos enviadas pelo cliente")', { cor: '8A8A8A', tam: 15 }), { depois: 40 }); });
      if (!com) com = par(run(ok ? '—' : '(sem comentário)', { cor: 'AAAAAA', tam: 19 }), { depois: 0 });
      linhas.push(linha([
        celula(COLS[0], par(run(e.it.rotulo, { b: true, tam: 19 }), { depois: 0 })),
        celula(COLS[1], par(run(ok ? '✅ Aprovado' : '✏️ Ajustar', { b: true, cor: ok ? '0F5132' : '8A3A00', tam: 19 }), { depois: 0 }), { fundo: ok ? 'DDF3E4' : 'FCE8D8' }),
        celula(COLS[2], com),
      ]));
    });
    x += tabela(COLS, linhas);
  });

  // O que ainda falta (resposta parcial)
  if (faltando.length) {
    x += par(run('⏳ Ainda sem resposta', { b: true, tam: 26 }), { antes: 320, depois: 40, keep: true });
    x += par(run('O cliente enviou só uma parte. Quando ele avaliar o restante, chega outro e-mail.', { cor: '666666', tam: 18 }), { depois: 100, keep: true });
    const porPeca = {};
    faltando.forEach((it) => { const k = 'Peça ' + it.peca.num + ' · ' + it.peca.tipoNome; (porPeca[k] = porPeca[k] || []).push(it.rotulo); });
    x += tabela([3300, LARG - 3300], Object.keys(porPeca).map((k) => linha([
      celula(3300, par(run(k, { b: true, tam: 19 }), { depois: 0 }), { fundo: 'E8F0FB' }),
      celula(LARG - 3300, par(run(porPeca[k].join(', '), { tam: 19 }), { depois: 0 })),
    ])));
  }
  x += par(run('Página de aprovação: ' + (ctx.linkCurto || ctx.linkAprovacao || ''), { cor: '9A9A9A', tam: 15 }), { antes: 400 });

  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const documento = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<w:document xmlns:w="' + W + '"><w:body>' + x +
    '<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1134" w:right="1134" w:bottom="1134" w:left="1134" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>' +
    '</w:body></w:document>';
  const tipos = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>' +
    '</Types>';
  const rels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>' +
    '</Relationships>';
  const nome = ('Ajustes – ' + projeto + ' – ' + Utilities.formatDate(new Date(envio.agora), fusoHorario_(), "dd-MM HH'h'mm"))
    .replace(/[\\/:*?"<>|]+/g, '').trim() + '.docx';
  const partes = [
    Utilities.newBlob(tipos, 'application/xml', '[Content_Types].xml'),
    Utilities.newBlob(rels, 'application/xml', '_rels/.rels'),
    Utilities.newBlob(documento, 'application/xml', 'word/document.xml'),
  ];
  return Utilities.zip(partes, nome).setContentType('application/vnd.openxmlformats-officedocument.wordprocessingml.document');
}

/** Subpasta "Ajustes" dentro da pasta do projeto (criada na primeira resposta). */
function pastaAjustes_(pastaId) {
  const projeto = DriveApp.getFolderById(pastaId);
  const it = projeto.getFoldersByName('Ajustes');
  return it.hasNext() ? it.next() : projeto.createFolder('Ajustes');
}

/** Reserva: pasta "Respostas dos clientes", ao lado da planilha (só se não der para gravar na pasta do projeto). */
function pastaRespostas_() {
  const props = PropertiesService.getScriptProperties();
  const salvo = props.getProperty('PASTA_RESPOSTAS');
  if (salvo) {
    try { const f = DriveApp.getFolderById(salvo); if (!f.isTrashed()) return f; } catch (e) { /* recria abaixo */ }
  }
  const NOME = 'Respostas dos clientes';
  let pai = null;
  try { const ps = DriveApp.getFileById(planilha_().getId()).getParents(); if (ps.hasNext()) pai = ps.next(); } catch (e) { /* sem pasta-mãe */ }
  let pasta = null;
  if (pai) { const it = pai.getFoldersByName(NOME); if (it.hasNext()) pasta = it.next(); }
  if (!pasta) {
    try { pasta = (pai || DriveApp.getRootFolder()).createFolder(NOME); } catch (e) { pasta = DriveApp.getRootFolder().createFolder(NOME); }
    // a equipe (aba "Equipe") ganha acesso de edição à pasta
    try {
      const eq = planilha_().getSheetByName(ABA_EQUIPE);
      if (eq && eq.getLastRow() >= 2) {
        eq.getRange(2, 2, eq.getLastRow() - 1, 1).getValues().forEach((l) => {
          const e = String(l[0] || '').trim();
          if (/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(e)) { try { pasta.addEditor(e); } catch (x) { /* ignora */ } }
        });
      }
    } catch (e) { /* ignora */ }
  }
  props.setProperty('PASTA_RESPOSTAS', pasta.getId());
  return pasta;
}

/**
 * Doc de ajustes do projeto (um por link de aprovação). Cada resposta entra no topo,
 * organizada por peça: aprovados, ajustes, trechos comentados e fotos enviadas.
 */
function registrarNoDocDeAjustes_(ctx, token, estado, status, envio) {
  const titulo = 'Ajustes – ' + [String(ctx.cliente || '').replace(/^@/, ''), ctx.acao, ctx.versao].filter(String).join(' – ');
  let doc = null;
  if (estado.docId) {
    try {
      if (!DriveApp.getFileById(estado.docId).isTrashed()) doc = DocumentApp.openById(estado.docId);
    } catch (e) { doc = null; }
  }
  if (!doc) {
    doc = DocumentApp.create(titulo);
    // vai para a subpasta "Ajustes" dentro da pasta do projeto; sem permissão lá, vai para "Respostas dos clientes"
    try {
      DriveApp.getFileById(doc.getId()).moveTo(pastaAjustes_(ctx.pastaId));
    } catch (e) {
      console.error('Sem acesso à pasta do projeto: ' + e);
      try { DriveApp.getFileById(doc.getId()).moveTo(pastaRespostas_()); } catch (e2) { console.error('Doc não movido: ' + e2); }
    }
    const b0 = doc.getBody();
    b0.getParagraphs()[0].setText(titulo).setHeading(DocumentApp.ParagraphHeading.TITLE);
    b0.appendParagraph('Respostas do cliente pela página de aprovação. A mais nova fica sempre no topo.')
      .setHeading(DocumentApp.ParagraphHeading.NORMAL).setItalic(true).setForegroundColor('#666666');
    estado.docId = doc.getId();
    salvarEstado_(token, estado);
  }
  const body = doc.getBody();
  const H = DocumentApp.ParagraphHeading;
  let i = Math.min(2, body.getNumChildren()); // logo abaixo do título e da explicação
  const par = (txt, cab) => {
    const p = body.insertParagraph(i++, txt);
    p.setHeading(cab || H.NORMAL).setItalic(false).setBold(false).setForegroundColor('#111111');
    return p;
  };
  const item = (txt, nivel) => {
    const li = body.insertListItem(i++, txt);
    li.setNestingLevel(nivel || 0).setGlyphType(nivel ? DocumentApp.GlyphType.HOLLOW_BULLET : DocumentApp.GlyphType.BULLET)
      .setItalic(false).setBold(false).setForegroundColor('#111111');
    return li;
  };
  const quando = Utilities.formatDate(new Date(envio.agora), fusoHorario_(), "dd/MM/yyyy 'às' HH'h'mm");
  par('Resposta de ' + envio.nome + ' – ' + quando + ((envio.faltando || []).length ? ' (parcial)' : ''), H.HEADING1);
  par((ctx.versao ? 'Versão: ' + ctx.versao + '   ·   ' : '') + 'Status: ' + status);
  envio.est.pecas.forEach((p) => {
    const daPeca = envio.enviados.filter((x) => x.it.peca.num === p.num);
    if (!daPeca.length) return;
    par('Peça ' + p.num + ' – ' + p.tipoNome, H.HEADING2);
    const oks = daPeca.filter((x) => x.d === 'ok').map((x) => x.it.rotulo);
    const ajustes = daPeca.filter((x) => x.d !== 'ok');
    if (oks.length) item('✅ Aprovado: ' + oks.join(', '));
    ajustes.forEach((x) => {
      const li = item('✏️ ' + x.it.rotulo + (x.c ? ': ' + x.c : ''));
      li.editAsText().setBold(0, Math.min(li.getText().length, ('✏️ ' + x.it.rotulo).length) - 1, true);
      (x.trechos || []).forEach((t) => item('Trecho “' + t.t + '” → ' + t.c, 1));
      (x.anexos || []).forEach((a) => item('📎 Foto enviada: ' + a + ' (pasta "Fotos enviadas pelo cliente")', 1));
    });
  });
  if ((envio.faltando || []).length) {
    par('⏳ Ainda sem resposta (o cliente enviou só uma parte):', H.HEADING2);
    const porPeca = {};
    envio.faltando.forEach((it) => { const k = 'Peça ' + it.peca.num + ' – ' + it.peca.tipoNome; (porPeca[k] = porPeca[k] || []).push(it.rotulo); });
    Object.keys(porPeca).forEach((k) => item(k + ': ' + porPeca[k].join(', ')));
  }
  try { body.insertHorizontalRule(i++); } catch (e) { par('————————————————'); }
  doc.saveAndClose();
  return 'https://docs.google.com/document/d/' + doc.getId() + '/edit';
}

// ------------------------------------------------------------
//  FOTOS ENVIADAS PELO CLIENTE (chamado pela página)
// ------------------------------------------------------------

/**
 * Guarda uma foto que o cliente mandou para substituir uma tela/bloco.
 * Vai para a subpasta "Fotos enviadas pelo cliente", dentro da pasta do projeto.
 */
function enviarFoto(token, chave, nomeOriginal, dataUrl) {
  const ctx = projetoPorToken_(String(token || ''));
  if (!ctx || !ctx.ativo) throw new Error('Este link de aprovação não está mais disponível.');
  const est = montarEstrutura_(ctx.pastaId);
  const it = listarItens_(est).find((x) => x.chave === chave);
  if (!it) throw new Error('Tela não encontrada. Recarregue a página.');
  const m = String(dataUrl || '').match(/^data:(image\/[\w.+-]+);base64,(.+)$/);
  if (!m) throw new Error('Envie um arquivo de imagem (JPG, PNG ou HEIC).');
  const bytes = Utilities.base64Decode(m[2]);
  if (bytes.length > 15 * 1024 * 1024) throw new Error('A imagem é grande demais (máximo 15 MB).');

  const pasta = DriveApp.getFolderById(ctx.pastaId);
  const it2 = pasta.getFoldersByName('Fotos enviadas pelo cliente');
  const destino = it2.hasNext() ? it2.next() : pasta.createFolder('Fotos enviadas pelo cliente');
  let total = 0;
  const fs = destino.getFiles();
  while (fs.hasNext()) { fs.next(); total++; }
  if (total >= 80) throw new Error('Limite de fotos deste projeto atingido. Envie pelo WhatsApp para a equipe.');

  const limpo = String(nomeOriginal || 'foto').replace(/[\\/:*?"<>|]+/g, '').slice(0, 60);
  const nome = 'Peça ' + it.peca.num + ' – ' + it.rotulo + ' – ' +
    Utilities.formatDate(new Date(), fusoHorario_(), 'dd-MM HH\'h\'mm') + ' – ' + limpo;
  destino.createFile(Utilities.newBlob(bytes, m[1], nome));
  return { nome };
}

// ------------------------------------------------------------
//  VÍDEO DO REELS (chamado pela página, em partes de 8 MB)
// ------------------------------------------------------------

/** Devolve um pedaço do vídeo n.º idx do projeto, a partir do byte "inicio". */
function obterVideoParte(token, idx, inicio) {
  const ctx = projetoLeve_(String(token || ''));
  if (!ctx.ativo) throw new Error('Este link de aprovação não está mais disponível.');
  const est = montarEstrutura_(ctx.pastaId);
  const v = (est.videos || [])[Number(idx)];
  if (!v) throw new Error('Vídeo não encontrado. Recarregue a página.');
  const PARTE = 4 * 1024 * 1024; // a página pede de 4 em 4 MB, várias partes ao mesmo tempo
  const ini = Math.max(0, Number(inicio) || 0);
  const fim = Math.min(ini + PARTE, v.tamanho) - 1;
  const r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + v.id + '?alt=media&supportsAllDrives=true', {
    headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken(), Range: 'bytes=' + ini + '-' + fim },
    muteHttpExceptions: true,
  });
  if (r.getResponseCode() !== 206 && r.getResponseCode() !== 200) throw new Error('Não consegui carregar o vídeo agora. Tente de novo.');
  return { dados: Utilities.base64Encode(r.getContent()), total: v.tamanho, mime: /quicktime/.test(v.mime) ? 'video/mp4' : v.mime };
}

/**
 * ============================================================
 *  Arquivo: Exemplo.gs
 *  Cria no seu Drive uma pasta de exemplo completa, no padrão,
 *  para testar o sistema (12 telas de stories, carrossel, feed,
 *  reels, logo e doc de textos) e já adiciona a linha na planilha.
 *  As imagens são geradas pelo próprio script (cores + "TELA 1"…).
 * ============================================================
 */

function criarPastaDeExemplo() {
  comAviso_(() => {
    const ui = SpreadsheetApp.getUi();
    const ok = ui.alert('Criar pasta de exemplo',
      'Vou criar no seu Drive a pasta "Exemplo – Maison Aurora – Verão" com imagens e um doc de textos, e adicionar uma linha de teste na aba Projetos. Leva cerca de 1 minuto. Continuar?',
      ui.ButtonSet.OK_CANCEL);
    if (ok !== ui.Button.OK) return;

    const raiz = DriveApp.createFolder('Exemplo – Maison Aurora – Verão');
    const sub = (nome) => raiz.createFolder(nome);
    const stories = sub('1 - Stories');
    const carrossel = sub('2 - Carrossel');
    const feed = sub('3 - Feed');
    const reels = sub('4 - Reels');
    const site = sub('5 - Site');

    // Stories: 12 telas, criadas fora de ordem para provar a ordenação natural
    [7, 2, 12, 1, 10, 4, 9, 3, 11, 5, 8, 6].forEach((n) => {
      const cor = (n - 1) * 27;
      stories.createFile(gerarPng_(360, 640, cor, ['TELA', String(n)]).setName('tela ' + n + '.png'));
    });
    stories.createFile(gerarPng_(360, 640, 0, ['LOGOS'], true).setName('abertura.png'));
    [1, 2, 3, 4].forEach((n) => {
      carrossel.createFile(gerarPng_(360, 450, 200 + n * 25, ['CARD', String(n)]).setName('card ' + n + '.png'));
    });
    feed.createFile(gerarPng_(360, 450, 20, ['POST']).setName('post.png'));
    reels.createFile(gerarPng_(360, 640, 300, ['CAPA']).setName('capa.png'));
    raiz.createFile(gerarPng_(480, 120, 0, ['LOGO'], true).setName('logo.png'));
    site.createFile(gerarPng_(480, 320, 30, ['CAPA']).setName('capa.png'));
    site.createFile(gerarPng_(360, 450, 120, ['IMAGEM', '1']).setName('imagem 1.png'));
    site.createFile(gerarPng_(360, 450, 160, ['IMAGEM', '2']).setName('imagem 2.png'));
    const mat = DocumentApp.create('Matéria');
    const mb = mat.getBody();
    mb.getParagraphs()[0].setText('Título: Maison Aurora apresenta a coleção Verão com desfile à beira-mar');
    [
      'Linha fina: Linho, algodão e cores de fim de tarde marcam a nova coleção, que chega às lojas nesta sexta',
      'Legenda da capa: Looks da coleção Verão — Foto: Divulgação',
      'Texto:',
      'Quando as primeiras peças cruzaram a passarela montada na areia, o público entendeu o tom da coleção: leveza, movimento e tecidos naturais.',
      'Imagem 1: O vestido Brisa em três cores — Foto: Divulgação',
      'A estilista conta que a ideia nasceu de viagens pelo litoral brasileiro. “Queria roupas que acompanhassem o dia inteiro, do café à praia”, explica.',
      'Intertítulo: Feito em pequenas séries',
      'Todas as peças são produzidas no Brasil, em séries curtas, com acabamento à mão.',
      'Imagem 2: Acessórios em palha natural — Foto: Divulgação',
      'A coleção estará disponível nas lojas e no site a partir desta sexta-feira.',
    ].forEach((t) => mb.appendParagraph(t));
    mat.saveAndClose();
    DriveApp.getFileById(mat.getId()).moveTo(site);

    // Doc de textos (com variações de escrita de propósito: "TELA 3 -", "Tela4:")
    const doc = DocumentApp.create('Textos');
    const body = doc.getBody();
    const titulo = (t) => body.appendParagraph(t).setHeading(DocumentApp.ParagraphHeading.HEADING2);
    const p = (t) => body.appendParagraph(t);
    body.getParagraphs()[0].setText('Textos – Maison Aurora – Verão');

    titulo('Peça 1 – Stories');
    const frases = [
      'Chegou o verão da Maison Aurora.',
      'Linho, algodão e cores de fim de tarde.',
      'Peças leves para dias longos.',
      'O vestido Brisa em três cores.',
      'Areia, terracota e azul-piscina.',
      'Feito no Brasil, em pequenas séries.',
      'A camisa Maré veste do café à praia.',
      'Acessórios em palha natural.',
      'Sandálias com tiras finas de couro.',
      'Combinações prontas para viajar.',
      'Disponível nas lojas e no site.',
      'Toque no link e conheça a coleção.',
    ];
    frases.forEach((f, i) => {
      const n = i + 1;
      if (n === 3) p('TELA 3 - ' + f);
      else if (n === 4) p('Tela4: ' + f);
      else p('Tela ' + n + ': ' + f);
    });
    p('Link: https://example.com/verao');
    p('');

    titulo('Peça 2 – Carrossel');
    p('Legenda: Quatro jeitos de usar o vestido Brisa neste verão ☀️');
    p('Do almoço de domingo ao jantar na praia, uma peça só. Qual é o seu favorito?');
    p('#MaisonAurora #Verao @maisonaurora.exemplo');
    p('Card 1: Com rasteirinha e chapéu de palha');
    p('Card 2: Com camisa amarrada na cintura');
    p('Card 3: Com sandália de salto e brinco dourado');
    p('Card 4: Com tênis branco e bolsa de crochê');
    p('');

    titulo('Peça 3 – Feed');
    p('Legenda: A coleção Verão chega às lojas nesta sexta. Linho lavado, cortes amplos e cores que lembram o fim da tarde. #MaisonAurora');
    p('');

    titulo('Peça 4 – Reels');
    p('Legenda: Sinta o vento. Coleção Verão já disponível. #MaisonAurora');
    p('Vídeo: https://example.com/video-verao');
    doc.saveAndClose();
    DriveApp.getFileById(doc.getId()).moveTo(raiz);

    // Linha de teste na planilha
    const sh = abaProjetos_();
    const m = mapaColunas_(sh);
    const row = primeiraLinhaVazia_(sh, m);
    const hoje = new Date();
    const prazo = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() + 2, 18, 0);
    const veic = new Date(hoje.getFullYear(), hoje.getMonth(), hoje.getDate() + 7);
    const valores = {
      'Cliente': 'Maison Aurora (exemplo)', 'Ação': 'Coleção Verão', 'Perfil Instagram': '@maisonaurora.exemplo',
      'Responsável': 'Teste', 'E-mail do responsável': Session.getEffectiveUser().getEmail(),
      'Veiculação': veic, 'Prazo de aprovação': prazo, 'Versão': 'V1', 'Link da pasta': raiz.getUrl(),
    };
    Object.keys(valores).forEach((k) => escrever_(sh, row, m, k, valores[k]));
    sh.setActiveRange(sh.getRange(row, 1));

    let msg = 'Pasta criada no seu Drive: "' + raiz.getName() + '".\nA linha ' + row + ' da aba Projetos foi preenchida com ela.\n\n';
    try {
      const r = gerarLink_(sh, row);
      msg += 'Validação: ' + r.texto + '\n\nLink de aprovação gerado. Use Aprovações → Abrir prévia para ver a página.';
    } catch (err) {
      msg += 'O link ainda não foi gerado: ' + err.message;
    }
    ui.alert('Exemplo pronto', msg, ui.ButtonSet.OK);
  });
}

/** Primeira linha sem Cliente e sem Link da pasta (as caixas "Ativo" não contam). */
function primeiraLinhaVazia_(sh, m) {
  const ultima = Math.max(sh.getLastRow(), 2);
  const cli = sh.getRange(2, m['Cliente'], ultima - 1, 1).getValues();
  const pas = sh.getRange(2, m['Link da pasta'], ultima - 1, 1).getValues();
  for (let i = 0; i < cli.length; i++) {
    if (!String(cli[i][0]).trim() && !String(pas[i][0]).trim()) return i + 2;
  }
  return ultima + 1;
}

// ------------------------------------------------------------
//  GERADOR DE PNG (sem serviços externos)
// ------------------------------------------------------------

const FONTE_5X7_ = {
  A: ['01110', '10001', '10001', '11111', '10001', '10001', '10001'],
  C: ['01111', '10000', '10000', '10000', '10000', '10000', '01111'],
  D: ['11110', '10001', '10001', '10001', '10001', '10001', '11110'],
  E: ['11111', '10000', '10000', '11110', '10000', '10000', '11111'],
  G: ['01111', '10000', '10000', '10011', '10001', '10001', '01111'],
  I: ['01110', '00100', '00100', '00100', '00100', '00100', '01110'],
  M: ['10001', '11011', '10101', '10101', '10001', '10001', '10001'],
  L: ['10000', '10000', '10000', '10000', '10000', '10000', '11111'],
  O: ['01110', '10001', '10001', '10001', '10001', '10001', '01110'],
  P: ['11110', '10001', '10001', '11110', '10000', '10000', '10000'],
  R: ['11110', '10001', '10001', '11110', '10100', '10010', '10001'],
  S: ['01111', '10000', '10000', '01110', '00001', '00001', '11110'],
  T: ['11111', '00100', '00100', '00100', '00100', '00100', '00100'],
  0: ['01110', '10001', '10011', '10101', '11001', '10001', '01110'],
  1: ['00100', '01100', '00100', '00100', '00100', '00100', '01110'],
  2: ['01110', '10001', '00001', '00010', '00100', '01000', '11111'],
  3: ['11110', '00001', '00001', '01110', '00001', '00001', '11110'],
  4: ['00010', '00110', '01010', '10010', '11111', '00010', '00010'],
  5: ['11111', '10000', '11110', '00001', '00001', '10001', '01110'],
  6: ['00110', '01000', '10000', '11110', '10001', '10001', '01110'],
  7: ['11111', '00001', '00010', '00100', '01000', '01000', '01000'],
  8: ['01110', '10001', '10001', '01110', '10001', '10001', '01110'],
  9: ['01110', '10001', '10001', '01111', '00001', '00010', '01100'],
  ' ': ['00000', '00000', '00000', '00000', '00000', '00000', '00000'],
};

function hslParaRgb_(h, s, l) {
  h = ((h % 360) + 360) % 360 / 360;
  const f = (n) => {
    const k = (n + h * 12) % 12;
    const a = s * Math.min(l, 1 - l);
    return Math.round(255 * (l - a * Math.max(-1, Math.min(k - 3, 9 - k, 1))));
  };
  return [f(0), f(8), f(4)];
}

/** Gera um PNG com degradê e texto grande em branco. Devolve um Blob. */
function gerarPng_(w, h, matiz, linhas, escuro) {
  const linha = w * 3 + 1;
  const raw = new Uint8Array(linha * h);
  const c1 = escuro ? [17, 17, 17] : hslParaRgb_(matiz, 0.45, 0.42);
  const c2 = escuro ? [17, 17, 17] : hslParaRgb_(matiz + 25, 0.5, 0.26);
  for (let y = 0; y < h; y++) {
    const t = y / Math.max(h - 1, 1);
    const o = y * linha;
    raw[o] = 0;
    const r = Math.round(c1[0] + (c2[0] - c1[0]) * t), g = Math.round(c1[1] + (c2[1] - c1[1]) * t), b = Math.round(c1[2] + (c2[2] - c1[2]) * t);
    for (let x = 0; x < w; x++) { const i = o + 1 + x * 3; raw[i] = r; raw[i + 1] = g; raw[i + 2] = b; }
  }
  // Texto
  const maiorLinha = Math.max.apply(null, linhas.map((s) => s.length));
  const escala = Math.max(2, Math.min(Math.floor((w * 0.78) / (maiorLinha * 6)), Math.floor((h * 0.7) / (linhas.length * 10))));
  const alturaTotal = linhas.length * 7 * escala + (linhas.length - 1) * 3 * escala;
  let y0 = Math.floor((h - alturaTotal) / 2);
  linhas.forEach((txt) => {
    const larg = txt.length * 6 * escala - escala;
    let x0 = Math.floor((w - larg) / 2);
    txt.toUpperCase().split('').forEach((ch) => {
      const gl = FONTE_5X7_[ch] || FONTE_5X7_[' '];
      for (let gy = 0; gy < 7; gy++) for (let gx = 0; gx < 5; gx++) {
        if (gl[gy][gx] !== '1') continue;
        for (let dy = 0; dy < escala; dy++) for (let dx = 0; dx < escala; dx++) {
          const px = x0 + gx * escala + dx, py = y0 + gy * escala + dy;
          if (px < 0 || py < 0 || px >= w || py >= h) continue;
          const i = py * linha + 1 + px * 3;
          raw[i] = 255; raw[i + 1] = 255; raw[i + 2] = 255;
        }
      }
      x0 += 6 * escala;
    });
    y0 += 10 * escala;
  });
  return montarPng_(w, h, raw);
}

function montarPng_(w, h, raw) {
  const paraAssinado = (arr) => Array.prototype.map.call(arr, (b) => (b > 127 ? b - 256 : b));
  // Compacta com o gzip do Apps Script e converte para o formato zlib exigido pelo PNG
  const gz = Utilities.gzip(Utilities.newBlob(paraAssinado(raw))).getBytes();
  const u = (i) => gz[i] & 0xff;
  let pos = 10;
  const flg = u(3);
  if (flg & 4) pos += 2 + (u(10) | (u(11) << 8));
  if (flg & 8) while (gz[pos++] !== 0) { /* nome */ }
  if (flg & 16) while (gz[pos++] !== 0) { /* comentário */ }
  if (flg & 2) pos += 2;
  const deflate = gz.slice(pos, gz.length - 8);

  let a = 1, b = 0;
  for (let i = 0; i < raw.length; i++) { a = (a + raw[i]) % 65521; b = (b + a) % 65521; }
  const adler = ((b << 16) | a) >>> 0;

  const out = [137, 80, 78, 71, 13, 10, 26, 10];
  const u32 = (n) => [(n >>> 24) & 255, (n >>> 16) & 255, (n >>> 8) & 255, n & 255];
  const pedaco = (tipo, dados) => {
    const t = tipo.split('').map((c) => c.charCodeAt(0));
    const corpo = t.concat(dados);
    u32(dados.length).concat(corpo, u32(crc32_(corpo))).forEach((x) => out.push(x));
  };
  pedaco('IHDR', u32(w).concat(u32(h), [8, 2, 0, 0, 0]));
  const z = [0x78, 0x9c];
  for (let i = 0; i < deflate.length; i++) z.push(deflate[i] & 0xff);
  pedaco('IDAT', z.concat(u32(adler)));
  pedaco('IEND', []);
  return Utilities.newBlob(paraAssinado(out), 'image/png');
}

let TABELA_CRC_ = null;
function crc32_(bytes) {
  if (!TABELA_CRC_) {
    TABELA_CRC_ = [];
    for (let n = 0; n < 256; n++) {
      let c = n;
      for (let k = 0; k < 8; k++) c = c & 1 ? 0xedb88320 ^ (c >>> 1) : c >>> 1;
      TABELA_CRC_[n] = c >>> 0;
    }
  }
  let c = 0xffffffff;
  for (let i = 0; i < bytes.length; i++) c = TABELA_CRC_[(c ^ bytes[i]) & 0xff] ^ (c >>> 8);
  return (c ^ 0xffffffff) >>> 0;
}


// ============================================================
//  PÁGINAS HTML (página do cliente, impressão e link encerrado)
// ============================================================

const HTML_PAGINA = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="robots" content="noindex, nofollow">
<link rel="preconnect" href="https://fonts.googleapis.com">
<link rel="preconnect" href="https://fonts.gstatic.com" crossorigin>
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:ital,wght@0,500;0,600;1,500&family=Hanken+Grotesk:wght@400;500;600;700&family=Open+Sans:ital,wght@0,400;0,600;0,700;0,800;1,400&family=Bodoni+Moda:opsz,wght@6..96,600;6..96,700&family=Courier+Prime:wght@400;700&family=Libre+Caslon+Text:wght@400;700&family=Barlow:ital,wght@1,600&family=Inter:wght@400;500;600&family=Inter+Tight:wght@500;600&display=swap">
<style>
/* Página de aprovação — mobile first, editorial, mockups em CSS */
:root {
  --bg: #FAF9F6;
  --papel: #FFFFFF;
  --tinta: #111111;
  --suave: #6B6863;
  --linha: #E6E2DB;
  --ok: #1E7A4C;
  --ajuste: #B0620B;
  --alerta: #B3261E;
  --ig-azul: #00376B;
  --serif: "Cormorant Garamond", "Didot", "Bodoni 72", Georgia, serif;
  --sans: "Hanken Grotesk", "Helvetica Neue", Arial, system-ui, sans-serif;
}
* { box-sizing: border-box; }
html { -webkit-text-size-adjust: 100%; }
body { margin: 0; background: var(--bg); color: var(--tinta); font: 16px/1.5 var(--sans); }
button, input, textarea { font: inherit; color: inherit; }
button { cursor: pointer; }
:focus-visible { outline: 2px solid var(--tinta); outline-offset: 2px; }
[hidden] { display: none !important; }
.sr { position: absolute; width: 1px; height: 1px; overflow: hidden; clip: rect(0 0 0 0); }

.wrap { max-width: 1040px; margin: 0 auto; padding: 0 max(18px, env(safe-area-inset-left)) 140px max(18px, env(safe-area-inset-right)); }

/* Faixa de prévia */
.previa { background: var(--tinta); color: #fff; text-align: center; font-size: 13px; padding: 8px 16px; letter-spacing: .02em; }

/* Topo */
.topo { padding: 36px 0 28px; border-bottom: 1px solid var(--linha); display: grid; gap: 18px; }
.logo { height: 44px; display: flex; align-items: center; }
.logo img { max-height: 44px; max-width: 200px; object-fit: contain; }
.eyebrow { font-size: 11.5px; letter-spacing: .18em; text-transform: uppercase; color: var(--suave); font-weight: 600; }
h1 { font-family: var(--serif); font-weight: 500; font-size: clamp(38px, 9vw, 64px); line-height: .98; margin: 6px 0 0; letter-spacing: -.01em; text-wrap: balance; }
h1 .cli { display: block; font-size: .42em; font-family: var(--sans); font-weight: 600; letter-spacing: .02em; margin-bottom: 8px; }
.meta { display: flex; flex-wrap: wrap; gap: 6px 18px; font-size: 13.5px; color: var(--suave); }
.meta b { color: var(--tinta); font-weight: 600; }
.prazo { display: inline-flex; align-items: baseline; gap: 10px; border: 1px solid var(--tinta); padding: 10px 14px; justify-self: start; }
.prazo span { font-size: 11px; letter-spacing: .16em; text-transform: uppercase; font-weight: 700; }
.prazo strong { font-family: var(--serif); font-size: 24px; font-weight: 600; line-height: 1; }
.mudou { background: var(--papel); border-left: 2px solid var(--tinta); padding: 12px 16px; font-size: 14.5px; white-space: pre-wrap; }
.mudou b { display: block; font-size: 11px; letter-spacing: .16em; text-transform: uppercase; margin-bottom: 4px; }
.instrucao { font-size: 15.5px; max-width: 52ch; margin: 0; }
.passos { background: #FFF6DC; border: 2px solid #E0A526; padding: 14px 16px; max-width: 560px; }
.passos-tit { display: block; font-size: 16px; margin-bottom: 6px; }
.passos ol { margin: 0; padding-left: 22px; display: grid; gap: 6px; font-size: 15px; line-height: 1.45; }
.fim-envio { margin: 48px auto 24px; max-width: 560px; border: 2px solid var(--tinta); background: #fff; padding: 22px 20px; display: grid; gap: 14px; }
.fim-envio h2 { margin: 0; font-family: "Cormorant Garamond", Georgia, serif; font-weight: 600; font-size: 28px; line-height: 1.1; }
.fim-prog { margin: 0; font-size: 15px; }
.fim-nota { margin: 0; font-size: 13.5px; color: var(--suave); }
.btn-enviar.grande { width: 100%; font-size: 17px; min-height: 58px; }
.campo-nome { display: grid; gap: 6px; max-width: 420px; }
.campo-nome label { font-size: 13px; font-weight: 600; }
.campo-nome input { padding: 13px 14px; border: 1px solid var(--linha); background: var(--papel); border-radius: 0; font-size: 16px; }
.campo-nome input.erro { border-color: var(--alerta); }
.campo-nome .msg { font-size: 13px; color: var(--alerta); }
.links-topo { display: flex; flex-wrap: wrap; gap: 8px 18px; font-size: 13.5px; }
.links-topo a { color: var(--tinta); text-underline-offset: 3px; }

/* Peça */
.peca { padding: 44px 0 8px; border-bottom: 1px solid var(--linha); }
.peca-cab { display: flex; flex-wrap: wrap; align-items: flex-end; justify-content: space-between; gap: 12px 20px; margin-bottom: 22px; }
.peca-num { font-size: 11.5px; letter-spacing: .18em; text-transform: uppercase; font-weight: 700; color: var(--suave); }
.peca h2 { font-family: var(--serif); font-weight: 500; font-size: clamp(30px, 6vw, 40px); line-height: 1.05; margin: 4px 0 0; }
.peca h2 small { font-family: var(--sans); font-size: 14px; color: var(--suave); font-weight: 500; margin-left: 8px; }
.btn-peca { border: 0; background: var(--ok); color: #fff; padding: 12px 18px; font-size: 15px; font-weight: 700; min-height: 48px; display: inline-flex; align-items: center; gap: 8px; box-shadow: 0 6px 16px -8px rgba(30,122,76,.8); }
.btn-peca:hover { background: #17633d; }
.dica-deslize { font-size: 12.5px; color: var(--suave); margin: -10px 0 12px; display: flex; justify-content: space-between; gap: 10px; }

/* Stories: fileira deslizante */
.fileira { display: flex; gap: 18px; overflow-x: auto; scroll-snap-type: x mandatory; margin: 0 calc(-1 * max(18px, env(safe-area-inset-left))); padding: 4px max(18px, env(safe-area-inset-left)) 18px; scroll-padding-inline: max(18px, env(safe-area-inset-left)); -webkit-overflow-scrolling: touch; }
.fileira::-webkit-scrollbar { height: 6px; }
.fileira::-webkit-scrollbar-thumb { background: var(--linha); border-radius: 3px; }
.story { flex: 0 0 min(76vw, 300px); scroll-snap-align: start; display: grid; gap: 12px; align-content: start; }

.rotulo { display: flex; align-items: center; gap: 8px; flex-wrap: wrap; min-height: 28px; }
.rotulo .tag { background: var(--tinta); color: #fff; font-weight: 700; font-size: 14px; letter-spacing: .04em; padding: 4px 10px; }
.selo { font-size: 12px; font-weight: 600; padding: 3px 8px; }
.selo.alt { background: #FDEBC8; color: #7A4100; }
.selo.ok { color: var(--ok); }
.selo.aj { color: var(--ajuste); }

/* Celular 9:16 */
.cel { position: relative; aspect-ratio: 9 / 16; width: 100%; background: #1b1b1b; border: 7px solid #111; border-radius: 30px; overflow: hidden; box-shadow: 0 18px 40px -22px rgba(0,0,0,.45); }
.cel .midia, .ig-slide .midia { position: absolute; inset: 0; }
.midia img { width: 100%; height: 100%; object-fit: cover; display: block; opacity: 0; transition: opacity .35s; }
.midia img.ok { opacity: 1; }
.midia .ph { position: absolute; inset: 0; display: grid; place-items: center; background: linear-gradient(110deg, #2a2a2a 30%, #353535 50%, #2a2a2a 70%); background-size: 220% 100%; animation: brilho 1.4s infinite linear; color: #9a9a9a; font-size: 12px; text-align: center; padding: 16px; }
.claro .midia .ph { background: linear-gradient(110deg, #EEECE8 30%, #F6F5F2 50%, #EEECE8 70%); background-size: 220% 100%; color: var(--suave); }
.midia.carregada .ph { display: none; }
.midia.falhou .ph { animation: none; cursor: pointer; }
@keyframes brilho { from { background-position: 120% 0 } to { background-position: -120% 0 } }
.st-topo { position: absolute; top: 10px; left: 10px; right: 10px; display: grid; gap: 8px; z-index: 2; }
.st-barras { display: flex; gap: 3px; }
.st-barras i { flex: 1; height: 2px; background: rgba(255,255,255,.38); border-radius: 2px; }
.st-barras i.on { background: #fff; }
.st-perfil { display: flex; align-items: center; gap: 7px; color: #fff; font-size: 12px; font-weight: 600; text-shadow: 0 1px 3px rgba(0,0,0,.5); }
.av-duplo { display: inline-flex; flex: none; }
.av-duplo .av + .av { margin-left: -9px; }
.nome-perfil { display: grid; line-height: 1.25; min-width: 0; }
.nome-perfil .u { display: block; font-weight: 700; }
.nome-perfil .n1 { display: inline-flex; align-items: center; gap: 3px; white-space: nowrap; vertical-align: middle; }
.nome-perfil small b { font-weight: 700; }
.selo-v { width: 14px; height: 14px; flex: none; vertical-align: -2px; display: inline-block; }
.ig-leg .selo-v { margin-left: 3px; }
.av-logo { background: #000 !important; color: #fff !important; }
.av-logo > span { display: grid; justify-items: center; line-height: .9; font-family: "Bodoni Moda", Didot, Georgia, serif; font-weight: 700; font-size: 6.5px; letter-spacing: -.01em; }
.av-logo small { font-family: "Hanken Grotesk", Arial, sans-serif; font-size: 3.4px; letter-spacing: .08em; font-weight: 700; margin-top: 1px; }
.ig-cab .av-logo > span { font-size: 9px; }
.ig-cab .av-logo small { font-size: 4.5px; }
.nome-perfil small { font-size: .82em; font-weight: 500; opacity: .9; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.av { width: 24px; height: 24px; border-radius: 50%; background: #d9d6d0; border: 1.5px solid #fff; display: grid; place-items: center; font-size: 10px; font-weight: 700; color: #111; flex: none; text-shadow: none; }
/* Texto e link por cima da tela, como no Instagram */
.cel { container-type: inline-size; }
.st-sobre { position: absolute; left: 7%; right: 7%; bottom: 9%; max-height: 66%; z-index: 2; display: flex; flex-direction: column; align-items: center; gap: 12px; transition: opacity .2s; pointer-events: none; }
.cel.sem-texto .st-sobre { opacity: 0; }
.st-texto { text-align: center; font-weight: 700; font-size: 10px; font-size: 4.2cqw; line-height: 1.5; }
/* Fonte dos stories por revista (estilos de texto do Instagram; equivalentes gratuitos mais próximos) */
section.fs-typewriter .st-texto { font-family: "Courier Prime", "Courier New", monospace; font-weight: 400; }   /* Vogue: Typewriter */
section.fs-literature .st-texto { font-family: "Libre Caslon Text", Georgia, serif; font-weight: 400; }        /* Casa Vogue: Literature */
section.fs-directional .st-texto { font-family: "Barlow", "Arial", sans-serif; font-style: italic; font-weight: 600; } /* GQ: Directional */
section.fs-classic .st-texto { font-family: "Helvetica Neue", Helvetica, Arial, sans-serif; font-weight: 600; } /* Glamour: Classic */
.st-texto.longo { font-size: 9px; font-size: 3.4cqw; }
.st-texto span { background: #fff; color: #111; padding: .12em .42em; border-radius: .3em; -webkit-box-decoration-break: clone; box-decoration-break: clone; white-space: pre-wrap; overflow-wrap: anywhere; }
.st-texto span.st-pils { display: block; background: none; padding: 0; }
.st-texto span.gap { display: block; background: none; padding: 0; font-size: 0; line-height: 0; height: 2.2cqw; overflow: hidden; }
.site-guia { background: #FFF6DC; border: 1.5px solid #E0A526; padding: 12px 14px; font-size: 14px; line-height: 1.45; color: #4A3200; margin-top: 10px; }
.site-guia ol { margin: 6px 0 0; padding-left: 20px; display: grid; gap: 3px; }
.peca-site [data-comentavel] { cursor: pointer; }
.peca-site [data-comentavel]:hover { background: rgba(224,165,38,.12); }
.dec-final { margin: 18px auto 0; max-width: 520px; border: 2px solid var(--tinta); padding: 14px; background: #fff; }
.dec-final .dec-rot { font-weight: 700; font-size: 16px; }
.site-final-dica { margin: 4px 0 10px; font-size: 13px; color: var(--suave); }
.ft-tit { margin: 0; font-weight: 700; font-size: 15px; }
/* matéria: a caixa de comentário abre na parte de baixo da tela, sem tirar o cliente do lugar onde está lendo */
.peca-site .form-trecho:not([hidden]) { position: fixed; left: 0; right: 0; bottom: 0; z-index: 70; max-height: 72vh; overflow: auto; border: 0; border-top: 3px solid #E0A526; box-shadow: 0 -10px 30px rgba(0,0,0,.22); padding: 14px 16px calc(14px + env(safe-area-inset-bottom)); }
@media (min-width: 700px) { .peca-site .form-trecho:not([hidden]) { left: 50%; right: auto; width: 560px; transform: translateX(-50%); } }
.versao-sis { margin: 28px 0 0; text-align: center; font-size: 11px; color: #B5B1AA; }
.st-aviso { background: #FFF3D6; border: 1.5px solid #E0A526; padding: 10px 12px 10px 10px; font-size: 13.5px; line-height: 1.4; font-weight: 600; color: #4A3200; }
.st-aviso ul { margin: 0; padding-left: 18px; display: grid; gap: 4px; }
.st-dica { margin: -4px 0 0; font-size: 12px; color: var(--suave); text-align: center; }
.story .cel { cursor: pointer; }
.sticker { background: #fff; color: #111; border-radius: 10px; padding: 7px 12px; font-size: 12px; font-weight: 700; display: flex; gap: 6px; align-items: center; max-width: 100%; box-shadow: 0 2px 10px rgba(0,0,0,.25); }
.sticker span { overflow: hidden; text-overflow: ellipsis; white-space: nowrap; color: #2a5bd7; }

.texto { background: var(--papel); border: 1px solid var(--linha); padding: 12px 14px; font-size: 14.5px; white-space: pre-wrap; overflow-wrap: anywhere; }
.texto .lbl, .bloco .lbl { display: block; font-size: 10.5px; letter-spacing: .16em; text-transform: uppercase; font-weight: 700; color: var(--suave); margin-bottom: 4px; }
.texto a, .bloco a { color: var(--tinta); }

/* Decisão */
.dec { display: grid; gap: 8px; position: relative; }
.fileira { position: relative; }
.dec-btns { display: grid; grid-template-columns: 1fr 1fr; gap: 8px; }
.dec-btns button { min-height: 48px; border: 1px solid var(--linha); background: var(--papel); font-weight: 600; font-size: 15px; display: flex; align-items: center; justify-content: center; gap: 6px; transition: background .15s, color .15s, border-color .15s; }
.dec-btns button:hover { border-color: var(--tinta); }
.dec-btns .b-ok.on { background: var(--ok); border-color: var(--ok); color: #fff; }
.dec-btns .b-aj.on { background: var(--ajuste); border-color: var(--ajuste); color: #fff; }
.dec textarea { width: 100%; min-height: 84px; resize: vertical; border: 1px solid var(--ajuste); background: #FFFBF5; padding: 10px 12px; font-size: 15px; border-radius: 0; }
.dec textarea.erro { border-width: 2px; }
.dec .info { font-size: 12.5px; color: var(--suave); margin: 0; }
.dec .info.alt { color: #7A4100; }
.dec.pulso { animation: pulso 1s 2; }
@keyframes pulso { 50% { box-shadow: 0 0 0 4px rgba(176,98,11,.35); } }

/* Post do Instagram */
.duas { display: grid; gap: 26px; }
@media (min-width: 820px) { .duas { grid-template-columns: minmax(0, 440px) minmax(0, 1fr); align-items: start; gap: 40px; } .duas.reels { grid-template-columns: minmax(0, 320px) minmax(0, 1fr); } }
.ig { background: var(--papel); border: 1px solid var(--linha); max-width: 470px; width: 100%; }
.ig-cab { display: flex; align-items: center; gap: 10px; padding: 10px 12px; font-size: 13.5px; font-weight: 700; }
.ig-cab .av { width: 36px; height: 36px; border: 0; font-size: 12px; position: relative; box-shadow: 0 0 0 2px #fff; }
.ig-cab .av::before { content: ""; position: absolute; inset: -4px; border-radius: 50%; z-index: -1; background: linear-gradient(45deg, #FEDA75, #FA7E1E, #D62976, #962FBF, #4F5BD5); }
.ig-cab { position: relative; z-index: 0; }
.ig-cab .nome-perfil { font-size: 14px; }
.ig-cab .nome-perfil small { font-size: 13px; font-weight: 400; opacity: 1; }
.ig-cab .pontos { margin-left: auto; letter-spacing: 2px; font-weight: 700; }
.ig-midia-w { position: relative; }
.ig-midia { display: flex; overflow-x: auto; scroll-snap-type: x mandatory; aspect-ratio: 4 / 5; background: #EEECE8; scrollbar-width: none; }
.ig-midia::-webkit-scrollbar { display: none; }
.ig-slide { flex: 0 0 100%; position: relative; scroll-snap-align: start; }
.ig-cont { position: absolute; top: 12px; right: 12px; background: rgba(17,17,17,.7); color: #fff; font-size: 12px; font-weight: 600; padding: 3px 9px; border-radius: 12px; font-variant-numeric: tabular-nums; }
.ig-seta { position: absolute; top: 50%; transform: translateY(-50%); width: 30px; height: 30px; border-radius: 50%; border: 0; background: rgba(255,255,255,.88); display: grid; place-items: center; box-shadow: 0 1px 4px rgba(0,0,0,.2); }
.ig-seta.esq { left: 10px; } .ig-seta.dir { right: 10px; }
.ig-seta[hidden] { display: none; }
.ig-acoes { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center; padding: 10px 12px 4px; }
.ig-acoes .esq { display: flex; gap: 14px; }
.ig-acoes .dir { justify-self: end; }
.ig-pontos { display: flex; gap: 4px; }
.ig-pontos i { width: 6px; height: 6px; border-radius: 50%; background: #C9C6C0; }
.ig-pontos i.on { background: #0095F6; }
.ig-leg { padding: 6px 12px 14px; font-size: 14px; line-height: 1.45; white-space: pre-wrap; overflow-wrap: anywhere; }
.ig-leg b { font-weight: 700; }
.ig-leg .h { color: var(--ig-azul); }
.ig-leg.curta { display: -webkit-box; -webkit-line-clamp: 3; -webkit-box-orient: vertical; overflow: hidden; }
.mais { border: 0; background: none; color: var(--suave); padding: 0 12px 12px; font-size: 14px; }

.lista-itens { display: grid; gap: 0; border-top: 1px solid var(--linha); }
.item-linha { display: grid; gap: 10px; padding: 16px 0; border-bottom: 1px solid var(--linha); }
.item-linha.atual .tag { outline: 2px solid var(--tinta); outline-offset: 2px; }
.item-linha .rotulo button.ir { border: 0; background: none; color: var(--suave); font-size: 12.5px; text-decoration: underline; text-underline-offset: 3px; padding: 0; }

/* Reels */
.cel.reels::after { content: ""; position: absolute; inset: 45% 0 0 0; background: linear-gradient(transparent, rgba(0,0,0,.65)); z-index: 1; }
.rl-play { border: 0; padding: 0; }
a.link-video { display: block; color: inherit; text-decoration: none; cursor: pointer; }
a.link-video:hover .rl-play { background: rgba(0,0,0,.6); transform: translate(-50%, -50%) scale(1.06); }
.rl-assistir { position: absolute; left: 50%; top: calc(50% + 46px); transform: translateX(-50%); z-index: 2; background: rgba(0,0,0,.6); color: #fff; font-size: 12.5px; font-weight: 600; padding: 6px 12px; border-radius: 14px; white-space: nowrap; }
.rl-play[data-video] { width: 68px; height: 68px; background: rgba(0,0,0,.5); box-shadow: 0 0 0 2px rgba(255,255,255,.85); }
.rl-carregando { position: absolute; left: 50%; top: calc(50% + 50px); transform: translateX(-50%); z-index: 3; background: rgba(0,0,0,.7); color: #fff; font-size: 12.5px; font-weight: 600; padding: 6px 12px; border-radius: 14px; white-space: nowrap; }
.cel video { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: cover; background: #000; z-index: 4; }
.cel.tocando::after, .cel.tocando .rl-info, .cel.tocando .rl-lado, .cel.tocando .rl-play { display: none; }
.rl-play { position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); width: 56px; height: 56px; border-radius: 50%; background: rgba(0,0,0,.35); display: grid; place-items: center; z-index: 2; }
.rl-info { position: absolute; left: 12px; right: 52px; bottom: 16px; color: #fff; z-index: 2; display: grid; gap: 6px; font-size: 12.5px; }
.rl-info .p { display: flex; align-items: center; gap: 7px; font-weight: 700; }
.rl-info .seguir { border: 1px solid rgba(255,255,255,.8); border-radius: 6px; padding: 1px 7px; font-size: 11px; }
.rl-info .leg { display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; white-space: pre-wrap; }
.rl-info .aud { display: flex; gap: 6px; align-items: center; opacity: .95; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }
.rl-lado { position: absolute; right: 10px; bottom: 20px; display: grid; gap: 16px; z-index: 2; color: #fff; }
.blocos { display: grid; gap: 14px; align-content: start; }
.bloco { background: var(--papel); border: 1px solid var(--linha); padding: 14px 16px; font-size: 14.5px; white-space: pre-wrap; overflow-wrap: anywhere; }
.btn-video { display: inline-flex; align-items: center; gap: 8px; background: var(--tinta); color: #fff; text-decoration: none; padding: 12px 16px; font-weight: 600; font-size: 14.5px; justify-self: start; }

/* Site (matéria) — mockup no estilo dos sites da Globo */
.site-wrap { display: grid; gap: 10px; }
.site-ferr { display: flex; flex-wrap: wrap; gap: 8px; align-items: center; justify-content: space-between; font-size: 13px; color: var(--suave); }
.site-ferr button { border: 2px solid var(--tinta); background: var(--papel); color: var(--tinta); padding: 10px 16px; font-size: 14.5px; font-weight: 700; min-height: 46px; display: inline-flex; align-items: center; gap: 8px; }
.site-ferr button:hover { background: #F0EDE7; }
.site-ferr button[aria-pressed="true"] { background: var(--tinta); color: #fff; border-color: var(--tinta); }
.site { background: #fff; border: 1px solid var(--linha); max-width: 820px; width: 100%; margin: 0 auto; color: #111; font-family: "Open Sans", Arial, sans-serif; box-shadow: 0 18px 40px -30px rgba(0,0,0,.35); }
.site-url { background: #F1F1F1; border-bottom: 1px solid #E2E2E2; padding: 7px 12px; font: 12px/1.3 var(--sans); color: #555; display: flex; align-items: center; gap: 6px; }
.site-url span { background: #fff; border-radius: 12px; padding: 3px 12px; flex: 1; min-width: 0; overflow: hidden; text-overflow: ellipsis; white-space: nowrap; }
.site-cab { display: grid; grid-template-columns: 1fr auto 1fr; align-items: center; gap: 8px; padding: 10px 14px; border-bottom: 1px solid #E5E5E5; }
.site-cab .menu { font-size: 13px; font-weight: 600; display: flex; align-items: center; gap: 6px; }
.site-cab .marca { display: flex; align-items: center; gap: 10px; justify-self: center; }
.site-cab .logo-txt { font-family: "Bodoni Moda", Didot, "Bodoni 72", serif; font-weight: 700; font-size: 26px; line-height: .9; letter-spacing: -.01em; text-align: center; }
.site-cab .logo-txt small { display: block; font-family: "Open Sans", Arial, sans-serif; font-size: 9.5px; font-weight: 800; letter-spacing: .08em; margin-top: 3px; }
.site-cab .secao { border-left: 1px solid #CFCFCF; padding-left: 10px; font-weight: 700; font-size: 13.5px; line-height: 1.15; }
.site-gq .logo-txt { font-size: 30px; letter-spacing: -.03em; }
.site-art { padding: 22px 20px 26px; }
@media (min-width: 700px) { .site-art { padding: 34px 48px 36px; } }
.site-chapeu { font-size: 12.5px; font-weight: 700; letter-spacing: .04em; text-transform: uppercase; color: var(--site-cor, #C4170C); margin-bottom: 8px; }
.site h1.site-tit { font-family: "Open Sans", Arial, sans-serif; font-weight: 800; font-size: 27px; line-height: 1.12; letter-spacing: -.035em; margin: 0 0 10px; color: #111; text-wrap: balance; }
@media (min-width: 700px) { .site h1.site-tit { font-size: 36px; } }
.site-fina { font-size: 17px; line-height: 1.4; color: #555; margin: 0 0 14px; letter-spacing: -.01em; }
.site-por { font-size: 13.5px; font-weight: 700; margin: 0; }
.site-por a { color: var(--site-cor, #C4170C); text-decoration: none; }
.site-data { font-size: 12.5px; color: #555; margin: 3px 0 0; }
.site-fig { margin: 18px -20px 0; }
@media (min-width: 700px) { .site-fig { margin-inline: -48px; } .site-fig.dentro { margin-inline: 0; } }
.site-fig.dentro { margin-inline: 0; }
.site-fig .site-img { position: relative; background: #EEE; min-height: 180px; }
.site-fig .midia { position: relative; }
.site-fig .midia img { width: 100%; height: auto; display: block; }
.site-fig .midia .ph { position: absolute; inset: 0; }
.site-fig .midia:not(.carregada) { aspect-ratio: 3 / 2; }
.site-fig figcaption { font-size: 12.5px; color: #555; padding: 7px 20px 0; }
.site-fig.dentro figcaption { padding-inline: 0; }
@media (min-width: 700px) { .site-fig:not(.dentro) figcaption { padding-inline: 48px; } }
.site-pub { text-align: center; font-size: 10.5px; letter-spacing: .12em; color: #888; margin: 18px 0 0; }
.site-p { font-size: 17.5px; line-height: 1.62; color: #333; margin: 20px 0 0; letter-spacing: -.005em; white-space: pre-wrap; overflow-wrap: anywhere; }
.peca .site h2.site-inter { font-family: "Open Sans", Arial, sans-serif; font-weight: 800; font-size: 21px; letter-spacing: -.02em; color: #111; margin: 28px 0 -8px; }
.site-prox { text-align: right; color: var(--site-cor, #C4170C); font-size: 15px; margin-top: 26px; padding-top: 14px; border-top: 1px solid #E5E5E5; }
.dec-site { margin: 10px 0 0; background: #F6F4F0; border-left: 3px solid var(--tinta); padding: 10px 12px; display: grid; gap: 8px; font-family: var(--sans); }
.dec-site .dec-rot { display: flex; flex-wrap: wrap; align-items: center; gap: 8px; font-size: 11.5px; font-weight: 700; letter-spacing: .1em; text-transform: uppercase; color: var(--suave); }
.dec-site .dec-btns button { min-height: 42px; font-size: 14px; }
.site-fig .dec-site { margin-inline: 20px; }
@media (min-width: 700px) { .site-fig:not(.dentro) .dec-site { margin-inline: 48px; } }
.site-fig.dentro .dec-site { margin-inline: 0; }
.so-leitura .dec-site { display: none; }

/* Ajustes: comentário geral + comentários em trechos */
.aj { display: grid; gap: 10px; border: 1px solid var(--ajuste); background: #FFFBF5; padding: 12px; }
.aj label, .aj .aj-tit { font-size: 12px; font-weight: 700; letter-spacing: .06em; text-transform: uppercase; color: #7A4100; margin: 0; }
.aj textarea { min-height: 64px; border: 1px solid #E6CFA8; background: #fff; }
.aj .cont { font-size: 11.5px; color: var(--suave); text-align: right; margin-top: -6px; }
.aj .aj-dica { font-size: 13px; color: var(--suave); margin: -4px 0 0; }
.frases { display: flex; flex-wrap: wrap; gap: 6px; }
.frases button { border: 1px dashed #D9A55A; background: #fff; text-align: left; font-size: 13px; line-height: 1.35; padding: 6px 9px; max-width: 100%; overflow-wrap: anywhere; }
.frases button:hover { background: #FFF1D9; border-style: solid; }
.form-trecho { display: grid; gap: 8px; background: #fff; border: 1px solid #E6CFA8; padding: 10px; }
.form-trecho .citado { font-size: 13.5px; border-left: 3px solid #E0A526; background: #FFF6DC; padding: 6px 9px; white-space: pre-wrap; overflow-wrap: anywhere; }
.form-trecho .citado[contenteditable] { outline: none; }
.form-trecho .acoes-t { display: flex; gap: 8px; flex-wrap: wrap; }
.form-trecho .acoes-t button { border: 1px solid var(--tinta); background: var(--tinta); color: #fff; padding: 9px 14px; font-weight: 600; font-size: 14px; }
.form-trecho .acoes-t button.sec { background: transparent; color: var(--tinta); }
.aviso-reescrita { font-size: 13px; color: #8C1D18; background: #FCE8E6; padding: 8px 10px; margin: 0; }
.lista-trechos { list-style: none; margin: 0; padding: 0; display: grid; gap: 6px; counter-reset: t; }
.lista-trechos li { display: grid; grid-template-columns: auto 1fr auto; gap: 8px; align-items: start; background: #fff; border: 1px solid #EFE2CC; padding: 8px 10px; font-size: 13.5px; }
.lista-trechos .num { background: #E0A526; color: #111; font-weight: 700; font-size: 11px; border-radius: 50%; width: 20px; height: 20px; display: grid; place-items: center; }
.lista-trechos q { display: block; color: var(--suave); font-size: 12.5px; overflow-wrap: anywhere; }
.lista-trechos .com { overflow-wrap: anywhere; }
.lista-trechos button { border: 0; background: none; color: var(--suave); font-size: 12px; text-decoration: underline; padding: 0; }
.anexos { display: grid; gap: 6px; }
.btn-anexo { position: relative; display: inline-flex; align-items: center; gap: 8px; justify-self: start; border: 1px dashed #B0620B; background: #fff; color: #7A4100; padding: 9px 14px; font-weight: 600; font-size: 14px; cursor: pointer; }
.btn-anexo:hover { background: #FFF1D9; }
.aj label.btn-anexo { text-transform: none; letter-spacing: 0; font-size: 14px; color: #7A4100; }
.btn-anexo input { position: absolute; inset: 0; opacity: 0; cursor: pointer; }
.lista-anexos { list-style: none; margin: 0; padding: 0; display: grid; gap: 4px; font-size: 13px; }
.lista-anexos li { display: flex; gap: 8px; align-items: center; background: #fff; border: 1px solid #EFE2CC; padding: 6px 9px; overflow-wrap: anywhere; }
.lista-anexos li.enviando { color: var(--suave); }
.lista-anexos button { margin-left: auto; border: 0; background: none; color: var(--suave); font-size: 12px; text-decoration: underline; padding: 0; flex: none; }
.site-doc { margin-top: 26px; padding: 14px 16px; background: #F6F4F0; font-family: var(--sans); font-size: 14.5px; display: grid; gap: 8px; }
.site-doc a { justify-self: start; display: inline-flex; align-items: center; gap: 8px; border: 1px solid #111; color: #111; text-decoration: none; padding: 9px 14px; font-weight: 600; }
.site-doc a:hover { background: #111; color: #fff; }
mark.trecho { background: #FFE08A; color: inherit; padding: 0 1px; border-radius: 2px; }
mark.trecho sup { font-size: .62em; font-weight: 700; background: #E0A526; color: #111; border-radius: 6px; padding: 0 4px; margin-left: 2px; font-family: var(--sans); }
.st-texto mark.trecho { background: #FFE08A; }
[data-comentavel] { -webkit-user-select: text; user-select: text; }
.btn-comentar-sel { position: fixed; z-index: 45; background: var(--tinta); color: #fff; border: 0; padding: 10px 14px; font-weight: 700; font-size: 14px; box-shadow: 0 6px 20px rgba(0,0,0,.25); }

.yt-duas { grid-template-columns: 1fr !important; }
@media (min-width: 900px) { .yt-duas { grid-template-columns: minmax(0, 560px) minmax(0, 1fr) !important; } }
.yt { background: #fff; border: 1px solid var(--linha); max-width: 640px; width: 100%; font-family: Roboto, Arial, sans-serif; }
.yt-player { position: relative; display: block; aspect-ratio: 16 / 9; background: #000; overflow: hidden; color: inherit; text-decoration: none; }
.yt-player .midia { position: absolute; inset: 0; }
.yt-play { position: absolute; top: 50%; left: 50%; transform: translate(-50%, -50%); z-index: 2; line-height: 0; filter: drop-shadow(0 2px 6px rgba(0,0,0,.35)); }
.yt-assistir { top: calc(50% + 38px); }
.yt-info { padding: 12px 14px 16px; display: grid; gap: 10px; }
.yt-tit { font-size: 17px; line-height: 1.3; font-weight: 700; margin: 0; color: #0f0f0f; overflow-wrap: anywhere; font-family: Roboto, Arial, sans-serif; }
.yt-canal { display: flex; align-items: center; gap: 10px; font-size: 14px; }
.yt-canal .av { width: 38px; height: 38px; border: 0; }
.yt-canal .av-logo > span { font-size: 9.5px; }
.yt-canal .av-logo small { font-size: 4.8px; }
.yt-canal small { display: block; color: #606060; font-size: 12px; }
.yt-canal b { font-weight: 600; }
.yt-inscrever { margin-left: auto; background: #0f0f0f; color: #fff; border-radius: 18px; padding: 8px 14px; font-size: 13.5px; font-weight: 600; }
.yt-desc { background: #f2f2f2; border-radius: 10px; padding: 10px 12px; font-size: 14px; line-height: 1.45; white-space: pre-wrap; overflow-wrap: anywhere; }
.yt-desc .h { color: #065fd4; }

.tk-midia { position: absolute; inset: 0; display: flex; overflow-x: auto; scroll-snap-type: x mandatory; scrollbar-width: none; }
.tk-midia::-webkit-scrollbar { display: none; }
.tk-fotos .ig-cont { top: 44px; z-index: 3; }
.tk-fotos .ig-seta { z-index: 3; }
.tk-fotos .ig-seta.dir { right: 62px; }
.tk-fotos .tk-lado { bottom: 90px; }
.tk-fotos .tk-info { bottom: 26px; }
.tk-pontos { position: absolute; left: 0; right: 0; bottom: 10px; justify-content: center; z-index: 3; }
.tk-pontos i { background: rgba(255,255,255,.5); }
.tk-pontos i.on { background: #fff; }
.tk-fotos-w { max-width: 360px; }
.ig-slide.link-video { display: block; }
.ig-slide video.auto { position: absolute; inset: 0; width: 100%; height: 100%; object-fit: cover; z-index: 1; background: #000; }
.tk-fotos .ig-slide video.auto { object-fit: contain; }
.ig-slide.rodando .rl-play, .ig-slide.rodando .rl-assistir { display: none; }
.ig-slide video.auto { transition: opacity .3s; }
.ig-slide .som { position: absolute; left: 10px; bottom: 10px; z-index: 2; background: rgba(0,0,0,.6); color: #fff; font-size: 12px; font-weight: 600; padding: 4px 10px; border-radius: 12px; }
.tk-fotos .ig-slide .som { bottom: auto; top: 44px; }
.tk-fotos .ig-slide .rl-assistir { top: auto; bottom: 34%; }
.cel.tk-fotos { background: #000; }
.cel.tk-fotos::after { inset: 72% 0 0 0; }
.tk-fotos .midia img { object-fit: contain; } /* telas estáticas: mostra a imagem inteira, com faixas pretas, como no modo foto do TikTok */
.cel.tk::after { content: ""; position: absolute; inset: 50% 0 0 0; background: linear-gradient(transparent, rgba(0,0,0,.6)); z-index: 1; }
.tk-topo { position: absolute; top: 14px; left: 0; right: 0; z-index: 2; display: flex; justify-content: center; gap: 14px; color: rgba(255,255,255,.75); font-size: 13px; font-weight: 600; text-shadow: 0 1px 3px rgba(0,0,0,.4); }
.tk-topo b { color: #fff; border-bottom: 2px solid #fff; padding-bottom: 3px; }
.tk-lado { position: absolute; right: 8px; bottom: 70px; z-index: 2; display: grid; gap: 14px; justify-items: center; color: #fff; }
.tk-av { position: relative; }
.tk-av .av { width: 40px; height: 40px; border: 1.5px solid #fff; }
.tk-av .av-logo > span { font-size: 9.5px; }
.tk-av i { position: absolute; left: 50%; bottom: -8px; transform: translateX(-50%); width: 18px; height: 18px; border-radius: 50%; background: #FE2C55; color: #fff; font-style: normal; font-size: 14px; font-weight: 700; display: grid; place-items: center; line-height: 1; }
.tk-ic { display: grid; justify-items: center; font-size: 11px; font-weight: 600; filter: drop-shadow(0 1px 2px rgba(0,0,0,.4)); }
.tk-ic svg { width: 28px; height: 28px; }
.tk-info { position: absolute; left: 12px; right: 60px; bottom: 16px; z-index: 2; color: #fff; display: grid; gap: 5px; font-size: 12.5px; text-shadow: 0 1px 3px rgba(0,0,0,.45); }
.tk-info > b { font-size: 14px; display: inline; }
.tk-info .selo-v { margin-left: 3px; }
.tk-pp { justify-self: start; background: rgba(255,255,255,.22); border-radius: 3px; padding: 2px 6px; font-size: 11px; font-weight: 600; }
.tk-info .leg { display: -webkit-box; -webkit-line-clamp: 2; -webkit-box-orient: vertical; overflow: hidden; white-space: pre-wrap; }
.tk-info .aud { display: flex; gap: 6px; align-items: center; overflow: hidden; white-space: nowrap; text-overflow: ellipsis; }

/* Barra fixa de progresso */
.barra { position: fixed; left: 0; right: 0; bottom: 0; z-index: 20; background: rgba(250,249,246,.94); backdrop-filter: blur(10px); -webkit-backdrop-filter: blur(10px); border-top: 1px solid var(--linha); padding: 12px max(18px, env(safe-area-inset-right)) calc(12px + env(safe-area-inset-bottom)) max(18px, env(safe-area-inset-left)); }
.barra-in { max-width: 1040px; margin: 0 auto; display: flex; align-items: center; gap: 16px; }
.prog { flex: 1; min-width: 0; display: grid; gap: 6px; }
.prog-txt { font-size: 13.5px; font-weight: 600; font-variant-numeric: tabular-nums; }
.prog-txt span { color: var(--suave); font-weight: 500; }
.prog-bar { height: 3px; background: var(--linha); }
.prog-bar i { display: block; height: 100%; background: var(--tinta); width: 0; transition: width .3s; }
.btn-enviar { background: var(--tinta); color: #fff; border: 0; padding: 14px 20px; font-weight: 700; font-size: 15px; min-height: 50px; white-space: nowrap; }
.btn-enviar[disabled] { opacity: .5; cursor: default; }
.btn-enviar.pronto { background: #1E7A46; animation: pulso 1.8s ease-out infinite; }
@keyframes pulso { 0% { box-shadow: 0 0 0 0 rgba(30,122,70,.55); } 70% { box-shadow: 0 0 0 14px rgba(30,122,70,0); } 100% { box-shadow: 0 0 0 0 rgba(30,122,70,0); } }

/* Janelas */
.fundo { position: fixed; inset: 0; background: rgba(17,17,17,.45); z-index: 30; display: grid; place-items: end center; padding: 0; }
@media (min-width: 640px) { .fundo { place-items: center; padding: 20px; } }
.janela { background: var(--papel); width: 100%; max-width: 520px; max-height: 88vh; overflow-y: auto; padding: 26px 22px calc(22px + env(safe-area-inset-bottom)); display: grid; gap: 14px; }
.janela h3 { font-family: var(--serif); font-weight: 500; font-size: 30px; line-height: 1.1; margin: 0; }
.janela ul { margin: 0; padding-left: 18px; font-size: 14.5px; color: var(--suave); }
.janela .acoes { display: grid; gap: 8px; }
.janela .acoes button, .janela .acoes a { min-height: 48px; border: 1px solid var(--tinta); background: transparent; font-weight: 600; font-size: 15px; display: flex; align-items: center; justify-content: center; text-decoration: none; color: var(--tinta); }
.janela .acoes .forte { background: var(--tinta); color: #fff; }
.janela .acoes .zap { background: #1F9D55; border-color: #1F9D55; color: #fff; }

.obrigado { position: fixed; inset: 0; z-index: 40; background: var(--bg); overflow-y: auto; }
.obrigado .wrap { padding-top: 56px; padding-bottom: 60px; display: grid; gap: 18px; max-width: 640px; }
.obrigado h2 { font-family: var(--serif); font-weight: 500; font-size: clamp(38px, 9vw, 54px); line-height: 1; margin: 0; }
.resumo { background: var(--papel); border: 1px solid var(--linha); padding: 18px; font-size: 15px; }
.resumo p { margin: 0 0 10px; }
.resumo p:last-child { margin: 0; }

.aviso { position: fixed; left: 50%; transform: translateX(-50%); bottom: calc(92px + env(safe-area-inset-bottom)); background: var(--tinta); color: #fff; padding: 11px 16px; font-size: 14px; z-index: 50; max-width: calc(100% - 32px); box-shadow: 0 8px 24px rgba(0,0,0,.2); }


/* ============ TEMA EDITORIAL (v92) ============ */
:root {
  --bg: #F2F2F0; --papel: #FFFFFF; --tinta: #111111; --suave: #6E6E6E; --linha: #D6D6D3;
  --sans: "Inter", "Helvetica Neue", Helvetica, Arial, sans-serif;
  --disp: "Inter Tight", "Inter", "Helvetica Neue", Helvetica, Arial, sans-serif;
}
body { background: var(--bg); font-family: var(--sans); font-size: 15px; letter-spacing: -.005em; }
.wrap { max-width: 1240px; padding-left: max(20px, env(safe-area-inset-left)); padding-right: max(20px, env(safe-area-inset-right)); }
.ed-rot { font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; color: var(--tinta); line-height: 1.5; }
.ed-rot::before { content: "[ "; } .ed-rot::after { content: " ]"; }
.ed-grade { display: grid; gap: 10px; }
@media (min-width: 820px) { .ed-grade { grid-template-columns: minmax(0, 440px) minmax(0, 1fr); gap: 0 40px; } }
.ed-barra { display: grid; grid-template-columns: 1fr auto; gap: 4px 16px; font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; padding: 14px 0 0; }
.ed-barra span:empty { display: none; }
@media (min-width: 820px) { .ed-barra { grid-template-columns: minmax(0, 440px) minmax(0, 1fr); column-gap: 40px; } }
@media (max-width: 819px) { .ed-barra { grid-template-columns: 1fr; } .ed-barra span:nth-child(2) { color: var(--suave); } }
.topo { padding: 0 0 30px; border-bottom: 1px solid var(--linha); gap: 22px; }
.logo { margin-top: 8px; }
.ed-hero { padding-top: 22px; align-items: end; }
@media (min-width: 820px) { .ed-hero { padding-top: 30px; } .ed-hero .ed-rot { align-self: start; padding-top: 8px; } }
h1 { font-family: var(--disp); font-weight: 500; text-transform: uppercase; font-size: clamp(28px, 7.4vw, 62px); line-height: .9; letter-spacing: -.035em; margin: 0; text-wrap: balance; overflow-wrap: anywhere; }
h1 .cli { display: block; font: inherit; letter-spacing: inherit; margin: 0; }
/* rótulo logo acima do texto dele, na mesma coluna */
@media (min-width: 820px) { .ed-pilha > * { grid-column: 2; } }
.ed-pilha > .ed-rot, .ed-pilha > div:first-child > .ed-rot { margin-bottom: 4px; }
.peca-cab.ed-pilha { gap: 12px 40px; }
.ed-aviso .ed-rot { color: var(--ajuste); }
/* Matéria de site: bloco "editar no Google Docs" (v98) — mesmo projeto gráfico: caixa branca, fio, botão preto */
.doc-edit { max-width: 820px; margin: 0 auto 28px; background: var(--papel); border: 1px solid var(--linha); color: var(--tinta); padding: 22px 24px; display: grid; gap: 16px; }
.doc-edit-tit { margin: 8px 0 4px; font-size: 19px; line-height: 1.3; font-weight: 500; letter-spacing: -.01em; }
.doc-edit-dica { margin: 0; font-size: 13.5px; line-height: 1.45; color: var(--suave); max-width: 56ch; }
.doc-edit-btn { justify-self: start; display: inline-flex; align-items: center; gap: 10px; background: var(--tinta); color: #fff; text-decoration: none; font-size: 12px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; padding: 14px 20px; min-height: 46px; }
.doc-edit-btn:hover { background: #333; }
.doc-edit.doc-fim { margin: 0 0 26px; }
@media (min-width: 700px) { .doc-edit { grid-template-columns: 1fr auto; align-items: center; gap: 28px; padding: 26px 30px; } }
@media (max-width: 699px) { .doc-edit { padding: 20px 18px; } .doc-edit-btn { justify-self: stretch; justify-content: center; letter-spacing: .03em; padding: 15px 12px; white-space: nowrap; } }
/* Site: guia e avaliação final no mesmo estilo do resto */
.site-guia { background: none; border: 0; padding: 0; margin: 0 0 28px; color: var(--tinta); font-size: 14px; }
.site-guia .passos { margin: 0; }
.dec-final { max-width: 820px; margin: 28px auto 0; border: 0; border-top: 1px solid var(--linha); background: none; padding: 20px 0 0; }
.dec-final .dec-rot { font-size: inherit; font-weight: 400; letter-spacing: 0; text-transform: none; color: var(--tinta); }
.site-final-dica { font-size: 13.5px; }
.site h1.site-tit { text-transform: none; } /* o título da matéria fica como no site, sem caixa-alta */
.ed-aviso p { margin: 0; font-size: 14px; line-height: 1.5; max-width: 46ch; }
.ed-datas { display: flex; flex-wrap: wrap; gap: 14px 40px; }
.topo .prazo { display: grid; border: 0; padding: 0; }
.ed-dt { display: grid; gap: 6px; }
.ed-dt strong { font-family: var(--disp); font-weight: 500; font-size: 19px; letter-spacing: -.01em; line-height: 1.1; text-transform: uppercase; }
@media (min-width: 820px) { .ed-hero h1 { grid-column: 2; grid-row: 1; } .ed-hero .ed-datas { grid-column: 1; grid-row: 1; align-self: end; padding-bottom: 6px; } }
@media (max-width: 819px) { .ed-hero { gap: 26px; } }
.mudou { background: none; border: 0; padding: 0; font-size: 14px; max-width: 46ch; }
.passos { background: none; border: 0; padding: 0 0 0 1.4em; margin: 0; max-width: 46ch; font-size: 14px; line-height: 1.5; display: grid; gap: 6px; }
.passos b { font-weight: 600; }
.ed-grade.instrucao { max-width: none; }
.peca-qtd { font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; color: var(--suave); margin-top: 2px; }
.links-topo a { font-size: 13px; }
/* Peças */
.peca { padding: 40px 0 20px; }
.peca-cab { margin-bottom: 24px; align-items: start; }
.peca-tit { display: grid; gap: 14px; justify-items: start; }
.peca h2 { font-family: var(--disp); font-weight: 500; text-transform: uppercase; font-size: clamp(26px, 6vw, 50px); line-height: .9; letter-spacing: -.035em; margin: 0; }
.peca-sub { font-size: 14px; color: var(--suave); }
.btn-peca { background: var(--tinta); color: #fff; box-shadow: none; font-size: 12px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; padding: 12px 18px; min-height: 44px; }
.btn-peca:hover { background: #333; }
.dica-deslize { font-size: 10.5px; letter-spacing: .06em; text-transform: uppercase; margin: -18px 0 14px; }
.rotulo .tag { background: none; color: var(--tinta); padding: 0; font-size: 10.5px; font-weight: 600; letter-spacing: .06em; text-transform: uppercase; }
.rotulo .tag::before { content: "[ "; } .rotulo .tag::after { content: " ]"; }
.item-linha.atual .tag { outline: 0; text-decoration: underline; text-underline-offset: 4px; }
.lista-itens, .item-linha { border-color: var(--linha); }
.dec-btns { gap: 6px; }
.dec-btns button { border-color: #D6D6D6; font-size: 13px; font-weight: 500; letter-spacing: .04em; text-transform: uppercase; min-height: 50px; }
.dec-btns button:hover { border-color: var(--tinta); }
.texto, .bloco { border-color: var(--linha); }
.texto .lbl, .bloco .lbl { font-size: 10.5px; letter-spacing: .06em; font-weight: 600; color: var(--tinta); }
.st-aviso { background: #fff; border: 0; font-weight: 500; color: var(--tinta); }
.ig, .yt { border-color: var(--linha); }
.btn-video { font-size: 12px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
/* Fim e envio */
.fim-envio { max-width: none; margin: 0; border: 0; padding: 48px 0 0; gap: 18px; }
@media (min-width: 820px) { .fim-envio { grid-template-columns: minmax(0, 440px) minmax(0, 1fr); column-gap: 40px; } .fim-envio > * { grid-column: 2; } }
.fim-envio h2 { font-family: var(--disp); font-weight: 500; text-transform: uppercase; font-size: clamp(24px, 4.8vw, 38px); line-height: .92; letter-spacing: -.035em; }
.fim-prog, .fim-nota { font-size: 14px; max-width: 46ch; }
.campo-nome label { font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
.campo-nome input { border: 0; border-bottom: 1px solid var(--tinta); padding: 10px 0; background: none; }
.btn-enviar { font-size: 12.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
.btn-enviar.grande { font-size: 13px; }
.ed-rodape { display: flex; justify-content: space-between; gap: 16px; margin-top: 48px; padding-top: 18px; font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
.ed-rodape span:last-child { color: var(--suave); }
/* Barra fixa */
.barra { background: rgba(242,242,240,.95); }
.prog-txt { font-size: 10.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
.prog-bar { height: 2px; }
/* Janelas e tela final */
.janela h3, .obrigado h2 { font-family: var(--disp); font-weight: 500; text-transform: uppercase; letter-spacing: -.03em; line-height: .95; }
.janela .acoes button, .janela .acoes a { font-size: 12.5px; font-weight: 500; letter-spacing: .06em; text-transform: uppercase; }
.obrigado { background: var(--bg); }
.obrigado .eyebrow { font-size: 10.5px; font-weight: 500; letter-spacing: .06em; color: var(--tinta); }
.obrigado .eyebrow::before { content: "[ "; } .obrigado .eyebrow::after { content: " ]"; }
.resumo { border-color: var(--linha); }
@media (prefers-reduced-motion: reduce) { *, *::before, *::after { animation: none !important; transition: none !important; } }
</style>
</head>
<body>
<script type="application/json" id="dados"><?!= dadosJson ?></script>

<div class="previa" id="faixa-previa" hidden>Prévia da equipe · o envio de respostas está desativado</div>

<div class="wrap">
  <header class="topo" id="topo"></header>
  <main id="pecas"></main>
  <section class="fim-envio ed-pilha" id="fim-envio">
    <div class="ed-rot">Enviar</div>
    <h2>Terminou?<br>Envie suas respostas</h2>
    <p class="fim-prog" id="fim-prog"></p>
    <div class="campo-nome"><label for="nome">Seu nome</label><input id="nome" autocomplete="name" placeholder="Ex.: Ana Souza" maxlength="80"><span class="msg" id="nome-msg" hidden>Preencha seu nome para enviar a resposta.</span></div>
    <button type="button" class="btn-enviar grande" id="btn-enviar-fim">Enviar respostas para a equipe</button>
    <p class="fim-nota">Suas marcações só chegam até a equipe quando você toca em <b>Enviar respostas</b>. Se ainda não avaliou tudo, pode enviar só uma parte e voltar depois por este mesmo link.</p>
  </section>
  <footer class="ed-rodape"><span>Globo Condé Nast · Estúdio de Criação</span><span id="versao-sis"></span></footer>
</div>

<div class="barra" id="barra">
  <div class="barra-in">
    <div class="prog">
      <div class="prog-txt" id="prog-txt">0 de 0 avaliadas</div>
      <div class="prog-bar"><i id="prog-bar"></i></div>
    </div>
    <button class="btn-enviar" id="btn-enviar" type="button">Enviar respostas</button>
  </div>
</div>

<div class="fundo" id="janela-faltam" hidden>
  <div class="janela" role="dialog" aria-modal="true" aria-labelledby="faltam-tit">
    <h3 id="faltam-tit"></h3>
    <p id="faltam-desc" style="margin:0;font-size:14.5px"></p>
    <ul id="faltam-lista"></ul>
    <div class="acoes">
      <button type="button" class="forte" id="btn-voltar-avaliar">Avaliar agora</button>
      <button type="button" id="btn-enviar-parcial">Enviar só o que já avaliei</button>
    </div>
    <p style="margin:6px 0 0;font-size:12.5px;color:var(--suave)">Se enviar agora, você pode voltar depois por este mesmo link para avaliar o que falta.</p>
  </div>
</div>

<section class="obrigado" id="obrigado" hidden>
  <div class="wrap">
    <div class="eyebrow">Resposta enviada</div>
    <h2>Recebemos sua resposta, obrigado!</h2>
    <p style="margin:0;color:var(--suave)">Este é o resumo do que foi enviado para a equipe:</p>
    <div class="resumo" id="resumo"></div>
    <div class="janela" style="padding:0;background:none;max-width:none">
      <div class="acoes">
        <a class="zap" id="btn-zap" href="#" target="_blank" rel="noopener" hidden>Também enviar pelo WhatsApp</a>
        <button type="button" id="btn-voltar">Voltar ao material</button>
      </div>
    </div>
  </div>
</section>

<div class="aviso" id="aviso" role="status" hidden></div>
<button type="button" class="btn-comentar-sel" id="btn-comentar-sel" hidden>💬 Comentar este trecho</button>

<script>
(function () {
  var D = JSON.parse(document.getElementById('dados').textContent);
  var P = D.projeto;
  var $ = function (id) { return document.getElementById(id); };
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  var CHAVE_RASCUNHO = 'aprov:' + D.token + ':' + (D.reset || 0); // muda quando a equipe limpa as respostas
  var guardar = function (k, v) { try { localStorage.setItem(k, JSON.stringify(v)); } catch (e) {} };
  var ler = function (k) { try { return JSON.parse(localStorage.getItem(k) || 'null'); } catch (e) { return null; } };
  var apagar = function (k) { try { localStorage.removeItem(k); } catch (e) {} };

  // ---------- ícones ----------
  var ICONE = {
    coracao: '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M12 20s-7-4.4-9.2-9A5 5 0 0 1 12 6a5 5 0 0 1 9.2 5c-2.2 4.6-9.2 9-9.2 9z" stroke-linejoin="round"/></svg>',
    balao: '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M20.5 12a8.5 8.5 0 1 1-3.6-6.9A8.5 8.5 0 0 1 20.5 12zM20.5 12l.5 8-4.6-2.4" stroke-linejoin="round"/></svg>',
    aviao: '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M21 3 10 13M21 3l-7 18-4-8-8-4 19-6z" stroke-linejoin="round"/></svg>',
    salvar: '<svg width="24" height="24" viewBox="0 0 24 24" fill="none" stroke="currentColor" stroke-width="1.8"><path d="M6 3h12v18l-6-5-6 5z" stroke-linejoin="round"/></svg>',
    link: '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#2a5bd7" stroke-width="2.4"><path d="M10 14a4 4 0 0 0 5.7 0l3-3a4 4 0 0 0-5.7-5.7l-1 1M14 10a4 4 0 0 0-5.7 0l-3 3a4 4 0 0 0 5.7 5.7l1-1" stroke-linecap="round"/></svg>',
    play: '<svg width="24" height="24" viewBox="0 0 24 24" fill="#fff"><path d="M8 5v14l11-7z"/></svg>',
    nota: '<svg width="13" height="13" viewBox="0 0 24 24" fill="#fff"><path d="M9 18V5l12-2v13M9 18a3 3 0 1 1-3-3 3 3 0 0 1 3 3zm12-2a3 3 0 1 1-3-3 3 3 0 0 1 3 3z" stroke="#fff" stroke-width="1.5"/></svg>',
    seta: function (d) { return '<svg width="14" height="14" viewBox="0 0 24 24" fill="none" stroke="#111" stroke-width="2.6"><path d="' + (d === 'esq' ? 'M15 5l-7 7 7 7' : 'M9 5l7 7-7 7') + '" stroke-linecap="round" stroke-linejoin="round"/></svg>'; }
  };
  var inicial = (P.perfil || '@').replace('@', '').charAt(0).toUpperCase() || '•';

  // Legenda do Instagram: perfil em negrito, #hashtags e @menções em azul
  function legendaIG(txt) {
    var h = esc(txt).replace(/(^|\\s)([#@][\\wÀ-ÿ.]+)/g, '$1<span class="h">$2</span>');
    return '<b>' + esc(P.perfil) + '</b> ' + h;
  }
  // @perfil e, embaixo, "Parceria paga com @marca" (coluna "Parceria com")
  // Cabeçalho como no Instagram: nome sem @, selo azul (perfis das revistas), "Parceria paga com marca"
  var LOGO_DO_PERFIL = {
    '@voguebrasil': ['VOGUE', 'BRASIL'], '@voguenoiva': ['VOGUE', 'NOIVA'], '@gqbrasil': ['GQ', 'BRASIL'],
    '@glamourbrasil': ['GLAMOUR', ''], '@casavoguebrasil': ['CASA', 'VOGUE']
  };
  var SELO = '<svg class="selo-v" viewBox="0 0 24 24" aria-label="Verificado"><path fill="#3897F0" d="M12 1.5l2.6 1.9 3.2-.1 1 3 2.6 1.9-1 3.1 1 3.1-2.6 1.9-1 3-3.2-.1L12 22.5l-2.6-1.9-3.2.1-1-3-2.6-1.9 1-3.1-1-3.1 2.6-1.9 1-3 3.2.1z"/><path fill="none" stroke="#fff" stroke-width="2.2" stroke-linecap="round" stroke-linejoin="round" d="M7.5 12.3l3 3 6-6.3"/></svg>';
  function usuario(h) { return String(h || '').replace(/^@/, ''); }
  function verificado(h) { return LOGO_DO_PERFIL[String(h || '').toLowerCase()] ? SELO : ''; }
  function nomePerfil(semCollab) {
    // Nomes no topo: revista (+ Vogue Noiva, se for o caso) (+ cliente, se for collab). Stories não têm post conjunto.
    var nomes = [P.perfil];
    if (P.perfil2 && !semCollab) nomes.push(P.perfil2);
    if (P.perfil3 && !semCollab) nomes.push(P.perfil3);
    var collab = P.collab && P.parceria && !semCollab;
    if (collab) nomes.push(P.parceria);
    var linha = nomes.map(function (h, i) {
      var sep = i < nomes.length - 2 ? ',' : '';
      return '<span class="n1">' + esc(usuario(h)) + verificado(h) + '</span>' + sep + (i === nomes.length - 2 ? ' e ' : i < nomes.length - 2 ? ' ' : '');
    }).join('');
    return '<span class="nome-perfil"><span class="u">' + linha + '</span>' +
      (P.parceria ? '<small>Parceria paga com <b>' + esc(usuario(P.parceria)) + '</b></small>' : '') + '</span>';
  }
  function umAvatar(h) {
    var lg = LOGO_DO_PERFIL[String(h || '').toLowerCase()];
    if (lg) return '<span class="av av-logo"><span>' + esc(lg[0]) + (lg[1] ? '<small>' + esc(lg[1]) + '</small>' : '') + '</span></span>';
    return '<span class="av">' + esc((usuario(h).charAt(0) || '•').toUpperCase()) + '</span>';
  }
  function avatar(semCollab) {
    var extras = (P.perfil2 ? umAvatar(P.perfil2) : '') + (P.perfil3 ? umAvatar(P.perfil3) : '');
    if (P.collab && P.parceria && !semCollab) return '<span class="av-duplo">' + umAvatar(P.perfil) + extras + umAvatar(P.parceria) + '</span>';
    if (P.perfil2 && !semCollab) return '<span class="av-duplo">' + umAvatar(P.perfil) + extras + '</span>';
    return umAvatar(P.perfil);
  }
  function linkCurto(u) { return String(u || '').replace(/^https?:\\/\\/(www\\.)?/, '').replace(/\\/$/, ''); }
  function linkSeguro(u) { return /^https?:\\/\\//i.test(u || '') ? u : ''; }

  // ---------- estado das respostas ----------
  var ITENS = [];          // { chave, rotulo, peca, el }
  var R = {};              // chave -> { d: 'ok'|'ajuste', c, sujo }
  var rascunho = ler(CHAVE_RASCUNHO) || {};

  // ---------- topo ----------
  function montarTopo() {
    var h = '<div class="ed-barra"><span>' + esc(D.topo || 'Aprovação de conteúdos') + '</span>' +
      '<span>' + (D.atualizado ? 'Atualizado ' + esc(D.atualizado) : '') + '</span></div>';
    if (D.logo != null) h += '<div class="logo"><div class="midia" data-img="' + D.logo + '" style="position:relative;height:44px;width:200px"><img alt="' + esc(P.cliente) + '" style="object-fit:contain;object-position:left center"></div></div>';
    // Datas (prazo e veiculação): ficam juntas; a que estiver em branco não aparece
    var datas = '';
    if (P.prazo) datas += '<div class="ed-dt prazo"><div class="ed-rot">Aprovar até</div><strong>' + esc(P.prazo) + '</strong></div>';
    if (P.veiculacao) datas += '<div class="ed-dt"><div class="ed-rot">Veiculação</div><strong>' + esc(P.veiculacao) + '</strong></div>';
    h += '<div class="ed-grade ed-hero">' +
      '<h1>' + (P.cliente ? '<span class="cli">' + esc(P.cliente) + '</span>' : '') + esc(P.acao || 'Material para aprovação') + '</h1>' +
      (datas ? '<div class="ed-datas">' + datas + '</div>' : '') + '</div>';
    if (P.mudou) h += '<div class="ed-grade"><div class="ed-rot">O que mudou</div><div class="mudou">' + esc(P.mudou) + '</div></div>';
    h += '<div class="ed-grade ed-pilha instrucao"><div class="ed-rot">Como responder</div><ol class="passos">' +
      '<li>Em cada tela, toque em <b>✅ Aprovado</b> ou <b>✏️ Ajustar</b>.</li>' +
      '<li>Para pedir uma mudança, toque em <b>✏️ Ajustar</b> e escreva o que mudar.</li>' +
      '<li>No final da página, escreva seu nome e toque em <b>Enviar respostas</b>. <u>Só assim a equipe recebe.</u></li>' +
      '</ol></div>';
    $('topo').innerHTML = h;
    var nome = ler('aprov:nome');
    if (nome) $('nome').value = nome;
    $('nome').addEventListener('input', function () { guardar('aprov:nome', this.value); this.classList.remove('erro'); $('nome-msg').hidden = true; });
  }

  // ---------- componentes ----------
  function midia(idx, claro) {
    if (idx == null) return '<div class="midia falhou"><div class="ph">Imagem não encontrada na pasta</div></div>';
    return '<div class="midia" data-img="' + idx + '"><div class="ph">Carregando imagem…</div><img alt=""></div>';
  }

  function selos(item) {
    var s = '';
    if (item.alterado) s += '<span class="selo alt">Alterado em ' + esc(item.alterado) + '</span>';
    return s;
  }

  // ---------- textos comentáveis ----------
  var TXTS = {};   // chave -> textos que o cliente pode comentar
  function siteDoc(peca) { return !!(peca && peca.tipo === 'site' && peca.site && peca.site.docUrl && peca.site.docEditavel); }
  var LIMITE = 700;
  function comentavel(item, texto, tag, cls, ig) {
    if (!texto) return '';
    var ch = item ? item.chave : '';
    return '<' + tag + ' class="' + (cls || '') + '"' + (ch ? ' data-comentavel="' + esc(ch) + '"' : '') + (ig ? ' data-ig="1"' : '') +
      ' data-orig="' + esc(texto) + '">' + (cls === 'st-pils' ? pilulas(fmtSeg(texto, ig)) : fmtSeg(texto, ig)) + '</' + tag + '>';
  }
  // Stories: cada parágrafo vira uma "pílula" branca; a linha em branco vira só um espaço (sem pílula vazia)
  function pilulas(h) {
    var partes = h.split(/(\\n[ \\t]*\\n\\s*)/), out = '', atual = '';
    var abertos = function (x) { return (x.match(/<mark/g) || []).length - (x.match(/<\\/mark>/g) || []).length; };
    for (var i = 0; i < partes.length; i++) {
      if (i % 2 === 1) {
        if (abertos(atual) > 0) { atual += partes[i]; continue; } // não quebra no meio de um trecho comentado
        out += '<span class="pil">' + atual + '</span><span class="gap">' + partes[i] + '</span>';
        atual = '';
      } else atual += partes[i];
    }
    return out + '<span class="pil">' + atual + '</span>';
  }
  function fmtSeg(t, ig) {
    var h = esc(t);
    return ig ? h.replace(/(^|\\s)([#@][\\wÀ-ÿ.]+)/g, '$1<span class="h">$2</span>') : h;
  }
  function renderComentaveis(chave) {
    var trs = (R[chave] && R[chave].trechos) || [];
    document.querySelectorAll('[data-comentavel="' + chave + '"]').forEach(function (el) {
      var txt = el.dataset.orig, ig = !!el.dataset.ig;
      var faixas = [];
      trs.forEach(function (tr, k) {
        var i = txt.indexOf(tr.t);
        if (i < 0) return;
        var f = i + tr.t.length;
        if (faixas.some(function (x) { return i < x.f && f > x.i; })) return;
        faixas.push({ i: i, f: f, n: k + 1 });
      });
      faixas.sort(function (a, b) { return a.i - b.i; });
      var h = '', pos = 0;
      faixas.forEach(function (x) {
        h += fmtSeg(txt.slice(pos, x.i), ig) + '<mark class="trecho">' + fmtSeg(txt.slice(x.i, x.f), ig) + '<sup>' + x.n + '</sup></mark>';
        pos = x.f;
      });
      h += fmtSeg(txt.slice(pos), ig);
      el.innerHTML = el.classList.contains('st-pils') ? pilulas(h) : h;
    });
  }
  function frasesDe(textos) {
    var out = [];
    textos.forEach(function (t) {
      String(t).split(/\\n+/).forEach(function (linha) {
        // frase termina em . ! ? … seguido de espaço (não quebra em "globo.com" nem "4.8")
        (linha.match(/\\S.*?(?:[.!?…]+["”’)]*(?=\\s|$)|$)/g) || []).forEach(function (f) { f = f.trim(); if (f.length > 1) out.push(f); });
      });
    });
    return out;
  }
  function normalizar(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[\\u0300-\\u036f]/g, '').replace(/[^a-z0-9#@\\s]/g, ' '); }
  // Diz se o comentário parece o texto reescrito (em vez de um apontamento)
  function pareceReescrita(com, base) {
    var a = normalizar(com).trim(), b = normalizar(base).trim();
    if (a.length < 40 || !b) return false;
    var pa = a.split(/\\s+/).filter(function (w) { return w.length > 3; });
    var pb = {}; b.split(/\\s+/).forEach(function (w) { pb[w] = 1; });
    var comuns = pa.filter(function (w) { return pb[w]; }).length;
    return pa.length >= 6 && comuns / pa.length >= 0.6;
  }

  function decisao(item, peca, textos) {
    if (!item) return '';
    ITENS.push({ chave: item.chave, rotulo: item.rotulo, peca: peca });
    TXTS[item.chave] = (textos || []).filter(Boolean);
    // valor inicial: rascunho > resposta anterior
    var rr = rascunho[item.chave];
    if (rr) R[item.chave] = { d: rr.d, c: rr.c || '', trechos: rr.trechos || [], anexos: rr.anexos || [], sujo: true };
    else if (item.anterior) R[item.chave] = { d: item.anterior.d, c: item.anterior.c || '', trechos: item.anterior.trechos || [], anexos: item.anterior.anexos || [], sujo: false };
    var info = '';
    if (item.alterado) {
      info = '<p class="info alt">Esta ' + (/^Card/.test(item.rotulo) ? 'peça' : 'tela') + ' mudou depois da sua resposta. Avalie de novo.' +
        (item.antes && item.antes.c ? ' Seu comentário anterior: “' + esc(item.antes.c) + '”' : '') + '</p>';
    } else if (item.anterior) {
      info = '<p class="info">Respondido em ' + esc(item.anterior.em) + '</p>';
    }
    return '<div class="dec" data-chave="' + esc(item.chave) + '">' +
      '<div class="dec-btns">' +
      '<button type="button" class="b-ok" aria-pressed="false">✅ Aprovado</button>' +
      '<button type="button" class="b-aj" aria-pressed="false">✏️ Ajustar</button>' +
      '</div>' +
      '<div class="aj" hidden>' +
      (TXTS[item.chave].length ?
        '<p class="aj-tit">Comentar um trecho do texto</p>' +
        (peca.tipo === 'site'
          ? '<p class="aj-dica">Toque em qualquer frase da matéria acima (ou selecione as palavras) para comentar. Aponte o que mudar; não é preciso reescrever o texto.</p>'
          : '<p class="aj-dica">Toque na frase que quer comentar' + (peca.tipo === 'stories' ? '' : ' ou selecione as palavras direto no texto') + '. Aponte o que mudar; não é preciso reescrever o texto.</p>' +
            '<div class="frases">' + frasesDe(TXTS[item.chave]).map(function (f) {
              return '<button type="button" data-frase="' + esc(f) + '">' + esc(f) + '</button>';
            }).join('') + '</div>') +
        '<div class="form-trecho" hidden>' + (peca.tipo === 'site' ? '<p class="ft-tit">Comentar este trecho</p>' : '') +
          '<div class="citado" contenteditable="true" spellcheck="false" aria-label="Trecho comentado (pode apagar palavras para deixar só o que interessa)"></div>' +
          '<textarea class="com-trecho" maxlength="' + LIMITE + '" placeholder="O que precisa mudar neste trecho? Ex.: trocar a palavra X por Y; dado errado; tirar a hashtag."></textarea>' +
          '<div class="cont"><span class="n">0</span>/' + LIMITE + '</div>' +
          '<p class="aviso-reescrita" hidden>Parece que você reescreveu o texto. Prefira apontar o que mudar (ex.: “trocar X por Y”). Se quiser manter assim, toque em Adicionar de novo.</p>' +
          '<div class="acoes-t"><button type="button" data-add-trecho>Adicionar comentário</button><button type="button" class="sec" data-cancel-trecho>Cancelar</button></div>' +
        '</div>' +
        '<ol class="lista-trechos"></ol>' : '') +
      (siteDoc(peca)
        ? '<p class="aj-dica"><b>Mudanças no texto: faça no Google Docs</b> (botão acima). Aqui, se quiser, avise a equipe ou peça outra coisa, como trocar uma foto.</p>' +
          '<label for="c-' + esc(item.chave) + '">Recado para a equipe (opcional)</label>'
        : '<label for="c-' + esc(item.chave) + '">Comentário geral' + (TXTS[item.chave].length ? ' (opcional)' : '') + '</label>') +
      '<textarea class="geral" id="c-' + esc(item.chave) + '" maxlength="' + LIMITE + '" placeholder="' + (siteDoc(peca) ? 'Ex.: já fiz as alterações no documento; trocar a foto de capa.' : peca.tipo === 'site' ? 'Ex.: trocar a foto de capa; o tom do texto está muito formal.' : 'Ex.: clarear a foto; trocar a ordem das telas.') + '"></textarea>' +
      '<div class="cont"><span class="n">0</span>/' + LIMITE + '</div>' +
      '<p class="aviso-reescrita geral-aviso" hidden>Parece que você reescreveu o texto. Prefira marcar o trecho acima e dizer o que mudar.</p>' +
      '<div class="anexos"><label class="btn-anexo">📎 Enviar foto para substituir<input type="file" accept="image/*" multiple data-anexo></label>' +
      '<ul class="lista-anexos"></ul></div>' +
      '</div>' +
      info + '</div>';
  }

  function cabecalhoPeca(p, extra) {
    var temItens = p.telas.some(function (t) { return t.item; }) || (p.post && p.post.item) || !!p.site;
    var qtd = p.tipo === 'stories' ? p.telas.length + (p.telas.length === 1 ? ' tela' : ' telas') :
      p.tipo === 'carrossel' ? p.telas.length + (p.telas.length === 1 ? ' card' : ' cards') :
      p.tipo === 'instazine' ? p.telas.length + (p.telas.length === 1 ? ' tela' : ' telas') :
      p.tipo === 'tiktok' && p.fotos ? p.telas.length + ' telas' : '';
    return '<div class="peca-cab ed-grade ed-pilha"><div><div class="ed-rot">Peça ' + (p.num < 10 ? '0' : '') + p.num + '</div>' + (qtd ? '<div class="peca-qtd">' + qtd + '</div>' : '') + '</div><div class="peca-tit">' +
      '<h2>' + esc(p.tipoNome) + '</h2>' +
      (p.titulo && p.titulo.toLowerCase() !== p.tipoNome.toLowerCase() ? '<div class="peca-sub">' + esc(p.titulo) + '</div>' : '') +
      (temItens && (p.tipo === 'stories' || p.tipo === 'carrossel' || p.tipo === 'instazine' || p.fotos) ? '<button type="button" class="btn-peca" data-aprovar-peca="' + p.num + '">✅ Aprovar peça inteira</button>' : '') +
      '</div></div>' + (extra || '');
  }

  // ---------- peças ----------
  function stories(p) {
    var n = p.telas.length;
    var h = cabecalhoPeca(p, n > 1 ? '<div class="dica-deslize"><span>Deslize para o lado para ver todas as telas →</span><span class="cont" data-cont>1 / ' + n + '</span></div>' : '');
    h += '<div class="fileira" data-fileira>';
    p.telas.forEach(function (t, i) {
      var barras = '';
      for (var k = 0; k < n; k++) barras += '<i class="' + (k <= i ? 'on' : '') + '"></i>';
      var link = linkSeguro(t.link);
      var temSticker = !!(link || t.linkTexto || t.link === 'sticker');
      var rotSticker = t.linkTexto || (link ? linkCurto(link) : 'Link');
      h += '<article class="story" id="it-' + (t.item ? esc(t.item.chave) : '') + '">' +
        '<div class="rotulo"><span class="tag">' + esc(t.rotulo) + '</span>' + (t.item ? selos(t.item) : '') + '</div>' +
        (linkSeguro(t.videoUrl) ? '<a class="cel link-video" href="' + esc(t.videoUrl) + '" target="_blank" rel="noopener" aria-label="Assistir ao vídeo desta tela no Google Drive">' : '<div class="cel">') + midia(t.img) +
        (linkSeguro(t.videoUrl) ? '<div class="rl-play">' + ICONE.play + '</div><span class="rl-assistir">Toque para assistir ao vídeo</span>' : '') +
        '<div class="st-topo"><div class="st-barras">' + barras + '</div><div class="st-perfil">' + avatar(true) + nomePerfil(true) + '</div></div>' +
        ((t.texto || temSticker) ? '<div class="st-sobre">' +
          (t.texto ? '<div class="st-texto' + (t.texto.length > 140 ? ' longo' : '') + '">' + comentavel(t.item, t.texto, 'span', 'st-pils') + '</div>' : '') +
          (temSticker ? '<div class="sticker">' + ICONE.link + '<span>' + esc(rotSticker) + '</span></div>' : '') +
          '</div>' : '') +
        (linkSeguro(t.videoUrl) ? '</a>' : '</div>') +
        (t.item ? '<div class="st-aviso"><ul>' +
          '<li>Tamanho e localização da fonte serão ajustados na hora da postagem.</li>' +
          '<li>Favor pontuar os ajustes de texto no campo destacado para isso (botão ✏️ Ajustar).</li>' +
          '</ul></div>' + (t.texto ? '<p class="st-dica">Toque na tela para ver a imagem sem o texto</p>' : '') : '') +
        (link ? '<div class="texto"><span class="lbl">Link</span><a href="' + esc(link) + '" target="_blank" rel="noopener">' + esc(linkCurto(link)) + '</a></div>' : '') +
        (t.item ? decisao(t.item, p, [t.texto]) : '<div class="st-aviso"><ul><li>A capa de stories segue um padrão que não pode sofrer modificações.</li></ul></div>') + '</article>';
    });
    h += '</div>';
    if (p.post && p.post.legenda) h += '<div class="bloco" style="margin-top:6px"><span class="lbl">Legenda</span>' + esc(p.post.legenda) + '</div>';
    return h;
  }

  // Um slide do carrossel / TikTok em telas: foto, ou miniatura do vídeo que abre no Drive
  function slide(s) {
    var o = typeof s === 'object' && s ? s : { img: s };
    var url = linkSeguro(o.videoUrl);
    if (!url) return '<div class="ig-slide">' + midia(o.img) + '</div>';
    return '<a class="ig-slide link-video" ' + (o.videoAuto != null ? 'data-auto="' + Number(o.videoAuto) + '" ' : '') + 'href="' + esc(url) + '" target="_blank" rel="noopener" aria-label="Assistir ao vídeo no Google Drive">' + midia(o.img) +
      '<div class="rl-play">' + ICONE.play + '</div><span class="rl-assistir">Toque para assistir ao vídeo</span></a>';
  }
  function avisoVideo(t) {
    if (!linkSeguro(t.videoUrl)) return '';
    if (t.videoAuto != null) return '<p class="info" style="margin:0">▶ Esta tela é um vídeo: ele roda sozinho no post, sem som. Toque nele para ligar o som.</p>';
    return '<p class="info" style="margin:0">▶ Esta tela é um vídeo. Toque nela para assistir (abre no Google Drive, em outra aba).</p>';
  }

  function postIG(slides, legenda, multi, itemLeg) {
    var h = '<div class="ig claro"><div class="ig-cab">' + avatar() + nomePerfil() + '<span class="pontos">···</span></div>';
    h += '<div class="ig-midia-w"><div class="ig-midia" data-carrossel>';
    slides.forEach(function (s) { h += slide(s); });
    h += '</div>';
    if (multi) {
      h += '<span class="ig-cont" data-cont>1/' + slides.length + '</span>' +
        '<button type="button" class="ig-seta esq" data-seta="-1" aria-label="Card anterior" hidden>' + ICONE.seta('esq') + '</button>' +
        '<button type="button" class="ig-seta dir" data-seta="1" aria-label="Próximo card">' + ICONE.seta('dir') + '</button>';
    }
    h += '</div><div class="ig-acoes"><div class="esq">' + ICONE.coracao + ICONE.balao + ICONE.aviao + '</div><div class="ig-pontos">';
    if (multi) slides.forEach(function (_, i) { h += '<i class="' + (i ? '' : 'on') + '"></i>'; });
    h += '</div><div class="dir">' + ICONE.salvar + '</div></div>';
    if (legenda) {
      var longa = legenda.length > 160 || legenda.split('\\n').length > 3;
      h += '<div class="ig-leg' + (longa ? ' curta' : '') + '"><b>' + esc(usuario(P.perfil)) + '</b>' + verificado(P.perfil) + ' ' + comentavel(itemLeg, legenda, 'span', '', true) + '</div>' + (longa ? '<button type="button" class="mais" data-mais>mais</button>' : '');
    } else {
      h += '<div class="ig-leg" style="color:var(--suave)">(sem legenda no doc)</div>';
    }
    return h + '</div>';
  }

  function carrossel(p) {
    var h = cabecalhoPeca(p);
    h += '<div class="duas"><div style="display:grid;gap:14px">' + postIG(p.telas.map(function (t) { return { img: t.img, videoUrl: t.videoUrl, videoAuto: t.videoAuto }; }), p.post && p.post.legenda, p.telas.length > 1, p.post && p.post.item) +
      '<div class="st-aviso" style="max-width:470px"><ul><li>Favor pontuar os ajustes de texto no campo destacado para isso (botão ✏️ Ajustar).</li></ul></div></div>';
    h += '<div class="lista-itens" data-lista>';
    p.telas.forEach(function (t, i) {
      h += '<div class="item-linha" data-card="' + i + '" id="it-' + (t.item ? esc(t.item.chave) : '') + '">' +
        '<div class="rotulo"><span class="tag">' + esc(t.rotulo) + '</span>' + (t.item ? selos(t.item) : '') +
        (p.telas.length > 1 ? '<button type="button" class="ir" data-ir="' + i + '">ver no post</button>' : '') + '</div>' +
        avisoVideo(t) +
        (t.texto ? '<div class="texto"><span class="lbl">' + (p.tipo === 'instazine' ? 'Texto da tela' : 'Texto do card') + '</span>' + comentavel(t.item, t.texto, 'span', '') + '</div>' : '') +
        decisao(t.item, p, [t.texto]) + '</div>';
    });
    if (p.post && p.post.item) {
      h += '<div class="item-linha" id="it-' + esc(p.post.item.chave) + '"><div class="rotulo"><span class="tag">Legenda</span>' + selos(p.post.item) + '</div>' +
        '<div class="texto">' + (p.post.legenda ? comentavel(p.post.item, p.post.legenda, 'span', '', true) : '<span style="color:var(--suave)">(sem legenda no doc)</span>') + '</div>' +
        decisao(p.post.item, p, [p.post.legenda]) + '</div>';
    }
    return h + '</div></div>';
  }

  // ---------- site (matéria) ----------
  var REVISTAS = {
    vogue: { logo: 'VOGUE', sub: 'BRASIL', dominio: 'vogue.globo.com' },
    voguenoiva: { logo: 'VOGUE', sub: 'NOIVA', dominio: 'vogue.globo.com/noiva' },
    vogueenoiva: { logo: 'VOGUE', sub: 'BRASIL', dominio: 'vogue.globo.com' },
    voguegq: { logo: 'VOGUE', sub: 'BRASIL', dominio: 'vogue.globo.com' },
    voguegqglamour: { logo: 'VOGUE', sub: 'BRASIL', dominio: 'vogue.globo.com' },
    gq: { logo: 'GQ', sub: 'BRASIL', dominio: 'gq.globo.com' },
    glamour: { logo: 'GLAMOUR', sub: '', dominio: 'glamour.globo.com' },
    casavogue: { logo: 'CASA VOGUE', sub: '', dominio: 'casavogue.globo.com' }
  };
  function decSite(item, p, textos) {
    if (!item) return '';
    return '<div class="dec-site" id="it-' + esc(item.chave) + '"><div class="dec-rot">' + esc(item.rotulo) + selos(item) + '</div>' + decisao(item, p, textos) + '</div>';
  }
  function figura(img, legenda, item, p, dentro) {
    var soLer = p && p.site && p.site.docUrl && p.site.docEditavel;
    return '<figure class="site-fig' + (dentro ? ' dentro' : '') + '"><div class="site-img claro">' + midia(img) + '</div>' +
      (legenda ? comentavel(soLer ? null : item, legenda, 'figcaption', '') : '') + '</figure>';
  }
  // Bloco de destaque "editar o texto no Google Docs" (matéria de site)
  function caixaDoc(url, fim) {
    return '<div class="doc-edit' + (fim ? ' doc-fim' : '') + '"><div class="doc-edit-txt">' +
      '<div class="ed-rot">' + 'Editar o texto' + '</div>' +
      '<p class="doc-edit-tit">' + 'Toda mudança no texto é feita no Google Docs, não nesta página.' + '</p>' +
      '<p class="doc-edit-dica">Escreva direto no texto: suas alterações ficam marcadas como sugestão para a equipe. É preciso estar conectado a uma conta Google.</p></div>' +
      '<a class="doc-edit-btn" href="' + esc(url) + '" target="_blank" rel="noopener">Abrir o documento para editar <span aria-hidden="true">↗</span></a></div>';
  }
  function site(p) {
    var S = p.site, R0 = REVISTAS[P.revista] || REVISTAS.vogue, it = S.item;
    var modoDoc = !!(S.docUrl && S.docEditavel);
    // No modo Docs o texto da prévia é só leitura (nada de tocar na frase para comentar)
    var cm = modoDoc ? function (item, texto, tag, cls, ig) { return comentavel(null, texto, tag, cls, ig); } : comentavel;
    var textos = [S.titulo, S.linhaFina, S.capa && S.capa.legenda];
    S.blocos.forEach(function (b) { textos.push(b.tipo === 'img' ? b.legenda : b.inter, b.tipo === 'img' ? '' : b.texto); });
    var h = cabecalhoPeca(p, modoDoc
      ? '<div class="ed-grade ed-pilha site-guia"><div class="ed-rot">Como avaliar a matéria</div>' +
        '<ol class="passos"><li>Leia a prévia abaixo: é como a matéria vai aparecer no site.</li>' +
        '<li>Para mudar o texto, use o botão <b>Abrir o documento para editar</b>, no fim da matéria, e escreva direto no Google Docs.</li>' +
        '<li>Depois, toque em <b>✅ Aprovado</b> ou <b>✏️ Ajustar</b>, logo abaixo do botão.</li></ol></div>'
      : '<div class="ed-grade ed-pilha site-guia"><div class="ed-rot">Como avaliar a matéria</div>' +
        '<ol class="passos"><li>Leia a matéria inteira, como vai aparecer no site.</li>' +
        '<li>Quer mudar algo? <b>Toque na frase</b> (ou selecione as palavras) e escreva o que mudar.</li>' +
        '<li>No fim da matéria, aprove ou confirme os ajustes.</li></ol></div>');
    h += '<div class="site-wrap"><div class="site site-' + esc(P.revista || 'generica') + '">';
    if (R0.dominio) h += '<div class="site-url">🔒 <span>' + esc(R0.dominio) + '/marcas-parceiras/</span></div>';
    h += '<div class="site-cab"><span class="menu">☰ Menu</span><span class="marca"><span class="logo-txt">' + esc(R0.logo) + (R0.sub ? '<small>' + esc(R0.sub) + '</small>' : '') + '</span></span>' +
      '<span class="secao">Marcas<br>Parceiras</span></div><article class="site-art">';
    if (S.chapeu) h += '<div class="site-chapeu">' + esc(S.chapeu) + '</div>';
    h += S.titulo ? cm(it, S.titulo, 'h1', 'site-tit') : '<h1 class="site-tit"><span style="color:#999">(sem título no doc)</span></h1>';
    if (S.linhaFina) h += cm(it, S.linhaFina, 'p', 'site-fina');
    h += '<p class="site-por">Por ' + (S.autor ? '<a>' + esc(S.autor) + '</a>, via ' : '') + 'Estúdio de Criação</p>';
    h += '<p class="site-data">' + esc(P.veiculacao || '') + '</p>';
    if (S.capa) h += figura(S.capa.img, S.capa.legenda, it, p, false) + '<p class="site-pub">CONTINUA DEPOIS DA PUBLICIDADE</p>';
    S.blocos.forEach(function (b) {
      if (b.tipo === 'img') { h += figura(b.img, b.legenda, it, p, true); return; }
      if (b.inter) h += cm(it, b.inter, 'h2', 'site-inter');
      h += cm(it, b.texto, 'p', 'site-p');
    });
    if (S.docUrl && !modoDoc) h += '<div class="site-doc"><span>Você pode acessar o arquivo em Docs por aqui:</span><a href="' + esc(S.docUrl) + '" target="_blank" rel="noopener">📄 Abrir o texto no Google Docs</a></div>';
    h += '<div class="site-prox">Próxima ›</div></article></div></div>';
    if (it) {
      h += '<div class="dec-site dec-final" id="it-' + esc(it.chave) + '">' + (modoDoc ? caixaDoc(S.docUrl, true) : '') +
        '<div class="dec-rot"><span class="ed-rot">Sua avaliação da matéria</span>' + selos(it) + '</div>' +
        (modoDoc
          ? '<p class="site-final-dica">Está tudo certo? Toque em <b>✅ Aprovado</b>. Mudou algo no documento ou quer trocar uma foto? Toque em <b>✏️ Ajustar</b>.</p>'
          : '<p class="site-final-dica">Seus comentários em trechos aparecem numerados no texto e listados aqui. Pode comentar quantos trechos quiser.</p>') +
        decisao(it, p, modoDoc ? [] : textos.filter(Boolean)) + '</div>';
    }
    return h;
  }

  function feed(p) {
    var post = p.post || {};
    var h = cabecalhoPeca(p);
    h += '<div class="duas"><div>' + postIG([post.img], post.legenda, false, post.item) + '</div><div class="blocos" id="it-' + (post.item ? esc(post.item.chave) : '') + '">';
    h += '<div class="rotulo"><span class="tag">Post</span>' + (post.item ? selos(post.item) : '') + '</div>';
    if (post.legenda) h += '<div class="bloco"><span class="lbl">Legenda</span>' + comentavel(post.item, post.legenda, 'span', '', true) + '</div>';
    if (linkSeguro(post.link)) h += '<div class="bloco"><span class="lbl">Link</span><a href="' + esc(post.link) + '" target="_blank" rel="noopener">' + esc(linkCurto(post.link)) + '</a></div>';
    h += decisao(post.item, p, [post.legenda]) + '</div></div>';
    return h;
  }

  // ---------- TikTok (igual ao reels, com a cara do TikTok) ----------
  function tiktokFotos(p) {
    var post = p.post || {}, n = p.telas.length;
    var h = cabecalhoPeca(p);
    var ic = function (svg) { return '<span class="tk-ic">' + svg + '<small></small></span>'; };
    var pts = '';
    p.telas.forEach(function (_, i) { pts += '<i class="' + (i ? '' : 'on') + '"></i>'; });
    h += '<div class="duas reels"><div style="display:grid;gap:14px"><div class="tk-fotos-w"><div class="cel tk tk-fotos">' +
      '<div class="tk-midia" data-carrossel>';
    p.telas.forEach(function (t) { h += slide(t); });
    h += '</div>' +
      '<span class="ig-cont" data-cont>1/' + n + '</span>' +
      '<button type="button" class="ig-seta esq" data-seta="-1" aria-label="Tela anterior" hidden>' + ICONE.seta('esq') + '</button>' +
      '<button type="button" class="ig-seta dir" data-seta="1" aria-label="Próxima tela">' + ICONE.seta('dir') + '</button>' +
      '<div class="tk-topo"><span>Seguindo</span><b>Para você</b></div>' +
      '<div class="tk-lado"><span class="tk-av">' + umAvatar(P.perfil) + '<i>+</i></span>' +
        ic(ICONE.coracao) + ic(ICONE.balao) + ic(ICONE.salvar) + ic(ICONE.aviao) + '</div>' +
      '<div class="tk-info"><div><b>' + esc(usuario(P.perfil)) + '</b>' + verificado(P.perfil) + '</div>' +
        (P.parceria ? '<span class="tk-pp">Parceria paga com ' + esc(usuario(P.parceria)) + '</span>' : '') +
        (post.legenda ? '<div class="leg">' + esc(post.legenda) + '</div>' : '') +
        '<div class="aud">' + ICONE.nota + '<span>som original – ' + esc(usuario(P.perfil)) + '</span></div></div>' +
      '<div class="ig-pontos tk-pontos">' + pts + '</div>' +
      '</div></div>' +
      '<div class="st-aviso" style="max-width:360px"><ul><li>Favor pontuar os ajustes de texto no campo destacado para isso (botão ✏️ Ajustar).</li></ul></div></div>';
    h += '<div class="lista-itens" data-lista>';
    p.telas.forEach(function (t, i) {
      h += '<div class="item-linha" data-card="' + i + '" id="it-' + esc(t.item.chave) + '">' +
        '<div class="rotulo"><span class="tag">' + esc(t.rotulo) + '</span>' + selos(t.item) +
        '<button type="button" class="ir" data-ir="' + i + '">ver no TikTok</button></div>' +
        avisoVideo(t) +
        (t.texto ? '<div class="texto"><span class="lbl">Texto da tela</span>' + comentavel(t.item, t.texto, 'span', '') + '</div>' : '') +
        decisao(t.item, p, [t.texto]) + '</div>';
    });
    if (post.item) {
      h += '<div class="item-linha" id="it-' + esc(post.item.chave) + '"><div class="rotulo"><span class="tag">Legenda</span>' + selos(post.item) + '</div>' +
        '<div class="texto">' + (post.legenda ? comentavel(post.item, post.legenda, 'span', '', true) : '<span style="color:var(--suave)">(sem legenda no doc)</span>') + '</div>' +
        decisao(post.item, p, [post.legenda]) + '</div>';
    }
    return h + '</div></div>';
  }

  function tiktok(p) {
    if (p.fotos) return tiktokFotos(p);
    var post = p.post || {};
    var urlVideo = linkSeguro(post.videoUrl) || linkSeguro(post.video);
    var h = cabecalhoPeca(p);
    var ic = function (svg, n) { return '<span class="tk-ic">' + svg + '<small>' + n + '</small></span>'; };
    h += '<div class="duas reels"><div>' + (urlVideo ? '<a class="cel tk link-video" href="' + esc(urlVideo) + '" target="_blank" rel="noopener" aria-label="Assistir ao vídeo no Google Drive">' : '<div class="cel tk">') + midia(post.img) +
      '<div class="tk-topo"><span>Seguindo</span><b>Para você</b></div>' +
      '<div class="rl-play">' + ICONE.play + '</div>' +
      (urlVideo ? '<span class="rl-assistir">Toque para assistir ao vídeo</span>' : '') +
      '<div class="tk-lado"><span class="tk-av">' + umAvatar(P.perfil) + '<i>+</i></span>' +
        ic(ICONE.coracao, '') + ic(ICONE.balao, '') + ic(ICONE.salvar, '') + ic(ICONE.aviao, '') + '</div>' +
      '<div class="tk-info"><div><b>' + esc(usuario(P.perfil)) + '</b>' + verificado(P.perfil) + '</div>' +
        (P.parceria ? '<span class="tk-pp">Parceria paga com ' + esc(usuario(P.parceria)) + '</span>' : '') +
        (post.legenda ? '<div class="leg">' + esc(post.legenda) + '</div>' : '') +
        '<div class="aud">' + ICONE.nota + '<span>som original – ' + esc(usuario(P.perfil)) + '</span></div></div>' +
      (urlVideo ? '</a>' : '</div>') + '</div>';
    h += '<div class="blocos" id="it-' + (post.item ? esc(post.item.chave) : '') + '"><div class="rotulo"><span class="tag">TikTok</span>' + (post.item ? selos(post.item) : '') + '</div>';
    if (urlVideo) h += '<p class="info" style="margin:0">▶ Toque no vídeo para assistir. Ele abre no Google Drive, em outra aba.</p>';
    if (post.legenda) h += '<div class="bloco"><span class="lbl">Legenda</span>' + comentavel(post.item, post.legenda, 'span', '', true) + '</div>';
    h += decisao(post.item, p, [post.legenda]) + '</div></div>';
    return h;
  }

  // ---------- YouTube (horizontal, sem parceria paga) ----------
  var CANAL = { vogue: 'Vogue Brasil', vogueenoiva: 'Vogue Brasil', voguegq: 'Vogue Brasil', voguegqglamour: 'Vogue Brasil', voguenoiva: 'Vogue Noiva', gq: 'GQ Brasil', glamour: 'Glamour Brasil', casavogue: 'Casa Vogue' };
  function youtube(p) {
    var post = p.post || {};
    var urlVideo = linkSeguro(post.videoUrl) || linkSeguro(post.video);
    var canal = CANAL[P.revista] || usuario(P.perfil);
    var h = cabecalhoPeca(p);
    h += '<div class="duas yt-duas"><div><div class="yt">' +
      (urlVideo ? '<a class="yt-player link-video" href="' + esc(urlVideo) + '" target="_blank" rel="noopener" aria-label="Assistir ao vídeo completo no Google Drive">' : '<div class="yt-player">') +
      '<div class="claro" style="position:absolute;inset:0">' + midia(post.img) + '</div>' +
      '<span class="yt-play"><svg width="68" height="48" viewBox="0 0 68 48"><path d="M66.5 7.7a8.5 8.5 0 0 0-6-6C55.2.3 34 .3 34 .3s-21.2 0-26.5 1.4a8.5 8.5 0 0 0-6 6C.1 13 .1 24 .1 24s0 11 1.4 16.3a8.5 8.5 0 0 0 6 6C12.8 47.7 34 47.7 34 47.7s21.2 0 26.5-1.4a8.5 8.5 0 0 0 6-6C67.9 35 67.9 24 67.9 24s0-11-1.4-16.3z" fill="#f00"/><path d="M45 24 27 14v20z" fill="#fff"/></svg></span>' +
      (urlVideo ? '<span class="rl-assistir yt-assistir">Toque para assistir em alta no Drive</span>' : '') +
      (urlVideo ? '</a>' : '</div>') +
      '<div class="yt-info">' +
        (post.titulo ? comentavel(post.item, post.titulo, 'h3', 'yt-tit') : '<h3 class="yt-tit" style="color:#999">(sem título no doc)</h3>') +
        '<div class="yt-canal">' + umAvatar(P.perfil) + '<div><b>' + esc(canal) + '</b>' + verificado(P.perfil) + '</div><span class="yt-inscrever">Inscrever-se</span></div>' +
        (post.legenda ? '<div class="yt-desc">' + comentavel(post.item, post.legenda, 'span', '', true) + '</div>' : '') +
      '</div></div></div>';
    h += '<div class="blocos" id="it-' + (post.item ? esc(post.item.chave) : '') + '"><div class="rotulo"><span class="tag">YouTube</span>' + (post.item ? selos(post.item) : '') + '</div>';
    if (urlVideo) h += '<p class="info" style="margin:0">▶ Toque no vídeo para assistir à versão completa, em alta qualidade, no Google Drive (abre em outra aba).</p>';
    if (post.titulo) h += '<div class="bloco"><span class="lbl">Título</span>' + comentavel(post.item, post.titulo, 'span', '') + '</div>';
    if (post.legenda) h += '<div class="bloco"><span class="lbl">Descrição</span>' + comentavel(post.item, post.legenda, 'span', '', true) + '</div>';
    h += decisao(post.item, p, [post.titulo, post.legenda]) + '</div></div>';
    return h;
  }

  function reels(p) {
    var post = p.post || {};
    var h = cabecalhoPeca(p);
    var urlVideo = linkSeguro(post.videoUrl) || linkSeguro(post.video);
    h += '<div class="duas reels"><div>' + (urlVideo ? '<a class="cel reels link-video" href="' + esc(urlVideo) + '" target="_blank" rel="noopener" aria-label="Assistir ao vídeo no Google Drive">' : '<div class="cel reels">') + midia(post.img) +
      '<div class="rl-play">' + ICONE.play + '</div>' +
      (urlVideo ? '<span class="rl-assistir">Toque para assistir ao vídeo</span>' : '') +
      '<div class="rl-lado">' + ICONE.coracao + ICONE.balao + ICONE.aviao + '</div>' +
      '<div class="rl-info"><div class="p">' + avatar() + nomePerfil() + '<span class="seguir">Seguir</span></div>' +
      (post.legenda ? '<div class="leg">' + esc(post.legenda) + '</div>' : '') +
      '</div>' +
      (urlVideo ? '</a>' : '</div>') + '</div>';
    h += '<div class="blocos" id="it-' + (post.item ? esc(post.item.chave) : '') + '"><div class="rotulo"><span class="tag">Reels</span>' + (post.item ? selos(post.item) : '') + '</div>';
    if (urlVideo) h += '<p class="info" style="margin:0">▶ Toque no vídeo para assistir. Ele abre no Google Drive, em outra aba.</p>';
    if (linkSeguro(post.video)) h += '<a class="btn-video" href="' + esc(post.video) + '" target="_blank" rel="noopener">' + ICONE.play.replace('width="24" height="24"', 'width="16" height="16"') + 'Assistir ao vídeo</a>';
    if (post.capa) h += '<div class="bloco"><span class="lbl">Texto da capa</span>' + comentavel(post.item, post.capa, 'span', '') + '</div>';
    if (post.legenda) h += '<div class="bloco"><span class="lbl">Legenda</span>' + comentavel(post.item, post.legenda, 'span', '', true) + '</div>';
    h += decisao(post.item, p, [post.capa, post.legenda]) + '</div></div>';
    return h;
  }

  // Projeto com pastas por revista: cada peça usa o perfil, o logo e a fonte da sua revista
  var PERFIL_REV = { vogue: '@voguebrasil', voguenoiva: '@voguenoiva', gq: '@gqbrasil', glamour: '@glamourbrasil', casavogue: '@casavoguebrasil' };
  var FONTE_STORIES = { vogue: 'typewriter', voguenoiva: 'typewriter', vogueenoiva: 'typewriter', voguegq: 'typewriter', voguegqglamour: 'typewriter', casavogue: 'literature', gq: 'directional', glamour: 'classic' };
  function montarPecas() {
    var h = '', P0 = P;
    D.pecas.forEach(function (p) {
      P = p.revista ? Object.assign({}, P0, { revista: p.revista, perfil: PERFIL_REV[p.revista] || P0.perfil, perfil2: '', perfil3: '' }) : P0;
      var corpo = p.tipo === 'stories' ? stories(p) : p.tipo === 'carrossel' || p.tipo === 'instazine' ? carrossel(p) : p.tipo === 'feed' ? feed(p) : p.tipo === 'site' ? site(p) : p.tipo === 'youtube' ? youtube(p) : p.tipo === 'tiktok' ? tiktok(p) : reels(p);
      h += '<section class="peca peca-' + p.tipo + (p.tipo === 'site' ? ' peca-site' : '') + ' fs-' + (FONTE_STORIES[P.revista] || 'typewriter') + '" data-peca="' + p.num + '">' + corpo + '</section>';
    });
    P = P0;
    $('pecas').innerHTML = h;
    ITENS.forEach(function (it) { pintarDecisao(it.chave); });
    atualizarProgresso();
  }

  // ---------- decisão: interação ----------
  function pintarDecisao(chave) {
    var el = document.querySelector('.dec[data-chave="' + chave + '"]');
    if (!el) return;
    var r = R[chave] || {};
    var ok = el.querySelector('.b-ok'), aj = el.querySelector('.b-aj'), ta = el.querySelector('textarea.geral');
    ok.classList.toggle('on', r.d === 'ok'); ok.setAttribute('aria-pressed', r.d === 'ok');
    aj.classList.toggle('on', r.d === 'ajuste'); aj.setAttribute('aria-pressed', r.d === 'ajuste');
    el.querySelector('.aj').hidden = r.d !== 'ajuste';
    if (ta.value !== (r.c || '')) ta.value = r.c || '';
    ta.parentNode.querySelector('.geral ~ .cont .n').textContent = ta.value.length;
    var lista = el.querySelector('.lista-trechos');
    if (lista) {
      lista.innerHTML = (r.trechos || []).map(function (tr, k) {
        return '<li><span class="num">' + (k + 1) + '</span><div><q>' + esc(tr.t.length > 140 ? tr.t.slice(0, 137) + '…' : tr.t) + '</q><span class="com">' + esc(tr.c) + '</span></div>' +
          '<button type="button" data-del-trecho="' + k + '">remover</button></li>';
      }).join('');
    }
    var la = el.querySelector('.lista-anexos');
    if (la) {
      la.innerHTML = (r.anexos || []).map(function (n, k) {
        return '<li>📎 <span>' + esc(n) + '</span><button type="button" data-del-anexo="' + k + '">tirar da lista</button></li>';
      }).join('') + (ENVIANDO[chave] ? '<li class="enviando">Enviando ' + ENVIANDO[chave] + (ENVIANDO[chave] > 1 ? ' fotos…' : ' foto…') + '</li>' : '');
    }
    renderComentaveis(chave);
  }
  var ENVIANDO = {};

  function marcar(chave, d) {
    var r = R[chave] || {};
    R[chave] = { d: r.d === d ? null : d, c: d === 'ok' ? '' : (r.c || ''), trechos: d === 'ok' ? [] : (r.trechos || []), anexos: d === 'ok' ? [] : (r.anexos || []), sujo: true };
    if (!R[chave].d) delete R[chave].d;
    pintarDecisao(chave);
    salvarRascunho();
    atualizarProgresso();
    if (R[chave].d === 'ajuste' && !(TXTS[chave] || []).length && !document.querySelector('.peca-site [data-chave="' + chave + '"] .aj .aj-dica')) {
      var ta = document.querySelector('.dec[data-chave="' + chave + '"] textarea.geral');
      if (ta && !ta.value) ta.focus();
    }
  }

  function salvarRascunho() {
    var r = {};
    Object.keys(R).forEach(function (k) { if (R[k].sujo && R[k].d) r[k] = { d: R[k].d, c: R[k].c, trechos: R[k].trechos || [], anexos: R[k].anexos || [] }; });
    rascunho = r;
    guardar(CHAVE_RASCUNHO, r);
    agendarRascunhoServidor(false);
  }

  // Rascunho no sistema: a equipe vê o que o cliente já marcou, mesmo se ele não tocar em "Enviar resposta"
  var timerRasc = null, ultimoRasc = '';
  function respostasParaEnviar() {
    return ITENS.filter(function (i) { return R[i.chave] && R[i.chave].d && R[i.chave].sujo; })
      .map(function (i) { return { chave: i.chave, d: R[i.chave].d, c: R[i.chave].c || (R[i.chave].d === 'ajuste' && siteDoc(i.peca) ? 'Alterações feitas no Google Docs.' : ''), trechos: R[i.chave].d === 'ajuste' ? (R[i.chave].trechos || []) : [], anexos: R[i.chave].d === 'ajuste' ? (R[i.chave].anexos || []) : [] }; });
  }
  function agendarRascunhoServidor(agora) {
    if (D.previa || !D.token) return;
    clearTimeout(timerRasc);
    timerRasc = setTimeout(enviarRascunhoServidor, agora ? 0 : 12000);
  }
  function enviarRascunhoServidor() {
    var respostas = respostasParaEnviar();
    if (!respostas.length) return;
    var payload = { nome: ($('nome') && $('nome').value || '').trim(), respostas: respostas };
    var j = JSON.stringify(payload);
    if (j === ultimoRasc) return;
    ultimoRasc = j;
    google.script.run.withFailureHandler(function () { ultimoRasc = ''; }).guardarRascunho(D.token, payload);
  }
  // Tentativa de envio que não deu certo: fica anotada na planilha (uma vez por motivo)
  var tentativasAvisadas = {};
  function registrarTentativa(motivo) {
    if (D.previa || !D.token || tentativasAvisadas[motivo]) return;
    tentativasAvisadas[motivo] = true;
    google.script.run.withFailureHandler(function () { delete tentativasAvisadas[motivo]; }).registrarTentativa(D.token, motivo);
  }

  function atualizarProgresso() {
    var total = ITENS.length;
    var feitos = ITENS.filter(function (i) { return R[i.chave] && R[i.chave].d; }).length;
    $('prog-txt').innerHTML = feitos + ' de ' + total + ' <span>avaliadas</span>';
    $('prog-bar').style.width = total ? (feitos / total * 100) + '%' : '0';
    var pronto = total > 0 && feitos === total;
    ['btn-enviar', 'btn-enviar-fim'].forEach(function (id) { if ($(id)) $(id).classList.toggle('pronto', pronto); });
    if ($('fim-prog')) $('fim-prog').innerHTML = pronto
      ? '✅ Você avaliou <b>todas as ' + total + '</b>. Falta só enviar.'
      : 'Você avaliou <b>' + feitos + ' de ' + total + '</b>. ' + (feitos ? 'Pode continuar ou enviar só o que já avaliou.' : 'Comece pelas peças acima.');
    if (pronto && !atualizarProgresso._avisou && Object.keys(R).some(function (k) { return R[k].sujo; })) {
      atualizarProgresso._avisou = true;
      avisar('Tudo avaliado! Agora toque em Enviar respostas.');
    }
  }

  document.addEventListener('click', function (e) {
    // vídeo leve rodando sozinho no carrossel/TikTok: o toque liga/desliga o som (não abre o Drive)
    var auto = e.target.closest('.ig-slide.rodando');
    if (auto && auto.querySelector('video')) {
      e.preventDefault();
      var va = auto.querySelector('video');
      va.muted = !va.muted;
      if (!va.muted) { var pr0 = va.play(); if (pr0 && pr0.catch) pr0.catch(function () {}); }
      auto.querySelector('.som').textContent = va.muted ? '🔇 Toque para ouvir' : '🔊 Som ligado';
      return;
    }
    var b = e.target.closest('.dec-btns button');
    if (b) { marcar(b.closest('.dec').dataset.chave, b.classList.contains('b-ok') ? 'ok' : 'ajuste'); return; }
    var ap = e.target.closest('[data-aprovar-peca]');
    if (ap) {
      var num = Number(ap.dataset.aprovarPeca);
      ITENS.forEach(function (it) { if (it.peca.num === num) { R[it.chave] = { d: 'ok', c: '', trechos: [], anexos: [], sujo: true }; pintarDecisao(it.chave); } });
      salvarRascunho(); atualizarProgresso();
      avisar('Peça ' + num + ' aprovada inteira');
      return;
    }
    var bv = e.target.closest('[data-video]');
    if (bv) { carregarVideo(Number(bv.dataset.video), bv.closest('.cel')); return; }
    var fr = e.target.closest('[data-frase]');
    if (fr) { abrirFormTrecho(fr.closest('.dec').dataset.chave, fr.dataset.frase); return; }
    var add = e.target.closest('[data-add-trecho]');
    if (add) { adicionarTrecho(add.closest('.dec').dataset.chave); return; }
    var can = e.target.closest('[data-cancel-trecho]');
    if (can) { var ft = can.closest('.form-trecho'); ft.hidden = true; ft.querySelector('.aviso-reescrita').hidden = true; return; }
    var dan = e.target.closest('[data-del-anexo]');
    if (dan) {
      var cha = dan.closest('.dec').dataset.chave;
      R[cha].anexos.splice(Number(dan.dataset.delAnexo), 1); R[cha].sujo = true;
      pintarDecisao(cha); salvarRascunho();
      avisar('Foto tirada da lista');
      return;
    }
    var del = e.target.closest('[data-del-trecho]');
    if (del) {
      var ch = del.closest('.dec').dataset.chave;
      R[ch].trechos.splice(Number(del.dataset.delTrecho), 1); R[ch].sujo = true;
      pintarDecisao(ch); salvarRascunho(); return;
    }
    if (e.target.id === 'btn-comentar-sel') {
      var bs = e.target; bs.hidden = true;
      if (bs._chave) { abrirFormTrecho(bs._chave, bs._texto); try { window.getSelection().removeAllRanges(); } catch (er) {} }
      return;
    }
    var fraseSite = e.target.closest('.peca-site [data-comentavel]');
    if (fraseSite && !(window.getSelection && String(window.getSelection()).trim())) {
      var fr0 = fraseNoToque(fraseSite, e);
      if (fr0) { abrirFormTrecho(fraseSite.dataset.comentavel, fr0); return; }
    }
    var lei = e.target.closest('[data-leitura]');
    if (lei) { var on = lei.getAttribute('aria-pressed') !== 'true'; lei.setAttribute('aria-pressed', on); lei.textContent = on ? '✏️ Mostrar os botões' : '👁 Ler sem os botões'; lei.closest('.peca').classList.toggle('so-leitura', on); return; }
    var m = e.target.closest('[data-mais]');
    if (m) { m.previousElementSibling.classList.remove('curta'); m.remove(); return; }
    var seta = e.target.closest('[data-seta]');
    if (seta) { var c = seta.parentNode.querySelector('[data-carrossel]'); c.scrollBy({ left: Number(seta.dataset.seta) * c.clientWidth, behavior: 'smooth' }); return; }
    var ir = e.target.closest('[data-ir]');
    if (ir) {
      var sec = ir.closest('.peca'), car = sec.querySelector('[data-carrossel]');
      car.scrollTo({ left: Number(ir.dataset.ir) * car.clientWidth, behavior: 'smooth' });
      (sec.querySelector('.ig') || car).scrollIntoView({ behavior: 'smooth', block: 'nearest' });
      return;
    }
    var celStory = e.target.closest('.story .cel:not(.link-video)');
    if (celStory && celStory.querySelector('.st-texto')) { celStory.classList.toggle('sem-texto'); }
    var falha = e.target.closest('.midia.falhou[data-img]');
    if (falha) { falha.classList.remove('falhou'); falha.querySelector('.ph').textContent = 'Carregando imagem…'; pedirImagem(Number(falha.dataset.img), true); }
  });

  document.addEventListener('input', function (e) {
    if (e.target.matches('.dec textarea.geral')) {
      var chave = e.target.closest('.dec').dataset.chave;
      R[chave] = R[chave] || { d: 'ajuste', trechos: [] };
      R[chave].c = e.target.value; R[chave].sujo = true;
      e.target.classList.remove('erro');
      e.target.parentNode.querySelector('.geral ~ .cont .n').textContent = e.target.value.length;
      e.target.parentNode.querySelector('.geral-aviso').hidden = !pareceReescrita(e.target.value, (TXTS[chave] || []).join(' '));
      salvarRascunho();
    }
    if (e.target.matches('.com-trecho')) {
      var ftx = e.target.closest('.form-trecho');
      ftx.querySelector('.cont .n').textContent = e.target.value.length;
      ftx.querySelector('.aviso-reescrita').hidden = true; ftx._confirmou = false;
    }
  });

  // ---------- vídeo do reels: baixa do Drive em partes (3 ao mesmo tempo) e toca no mockup ----------
  var PARTE_VIDEO = 4 * 1024 * 1024, PARALELO = 3;
  var VIDEOS = {};  // idx -> { url, partes, total, recebido, mime, carregando, querTocar, cel, erro }
  function baixarVideo(idx, cel) {
    var V = VIDEOS[idx] = VIDEOS[idx] || { partes: {}, recebido: 0, cel: cel };
    if (V.url || V.carregando) return V;
    V.carregando = true; V.erro = false; V.cel = cel;
    var aviso = cel.querySelector('.rl-carregando');
    var mostrar = function () {
      if (!V.querTocar || V.url) return;
      aviso.hidden = false;
      aviso.textContent = V.total ? 'Carregando o vídeo… ' + Math.min(99, Math.round(V.recebido / V.total * 100)) + '%' : 'Carregando o vídeo…';
    };
    var pendentes = [], ativos = 0;
    var terminar = function () {
      var pedacos = Object.keys(V.partes).map(Number).sort(function (a, b) { return a - b; }).map(function (k) { return V.partes[k]; });
      V.url = URL.createObjectURL(new Blob(pedacos, { type: V.mime || 'video/mp4' }));
      V.partes = {}; V.carregando = false;
      if (V.aoTerminar) V.aoTerminar(V.url);
      if (V.querTocar) tocarVideo(idx);
    };
    var pedir = function (ini) {
      ativos++;
      google.script.run
        .withSuccessHandler(function (r) {
          ativos--;
          var bin = atob(r.dados), u8 = new Uint8Array(bin.length);
          for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
          V.partes[ini] = u8; V.recebido += u8.length; V.mime = r.mime;
          if (V.total == null) {
            V.total = r.total;
            for (var o = PARTE_VIDEO; o < r.total; o += PARTE_VIDEO) pendentes.push(o);
          }
          mostrar();
          while (ativos < PARALELO && pendentes.length) pedir(pendentes.shift());
          if (!ativos && !pendentes.length) terminar();
        })
        .withFailureHandler(function (err) {
          ativos--; V.carregando = false; V.erro = true; V.partes = {}; V.recebido = 0; V.total = null;
          if (V.aoFalhar) V.aoFalhar();
          if (V.querTocar) { aviso.hidden = false; aviso.textContent = 'Não carregou. Toque no play para tentar de novo.'; avisar((err && err.message) || 'Não foi possível carregar o vídeo.'); }
        })
        .obterVideoParte(D.token, idx, ini);
    };
    pedir(0);
    return V;
  }
  // Vídeos leves do carrossel / TikTok em telas: carregam quando o post chega perto e rodam sozinhos (sem som, em loop).
  // 1º tenta tocar direto do Drive (rápido); se não der, baixa em partes pelo Apps Script; se nada der, o toque abre no Drive.
  function ligarVideosAuto() {
    var slides = document.querySelectorAll('.ig-slide[data-auto]');
    if (!slides.length) return;
    var temIO = 'IntersectionObserver' in window;
    var visivel = temIO ? new IntersectionObserver(function (ents) {
      ents.forEach(function (en) {
        var v = en.target.querySelector('video');
        if (!v || !en.target.classList.contains('rodando')) return;
        if (en.isIntersecting) { var pr = v.play(); if (pr && pr.catch) pr.catch(function () {}); } else v.pause();
      });
    }, { threshold: 0.6 }) : null;
    var iniciar = function (el) {
      if (el.dataset.iniciado) return;
      el.dataset.iniciado = '1';
      var idx = Number(el.dataset.auto);
      var m = /\\/file\\/d\\/([\\w-]+)/.exec(el.getAttribute('href') || '');
      var status = document.createElement('span'); status.className = 'som'; status.textContent = 'Carregando vídeo…';
      el.appendChild(status);
      var v = document.createElement('video');
      v.className = 'auto'; v.muted = true; v.defaultMuted = true; v.loop = true; v.playsInline = true; v.autoplay = true; v.preload = 'auto';
      v.setAttribute('muted', ''); v.setAttribute('playsinline', ''); v.setAttribute('webkit-playsinline', '');
      v.style.opacity = '0';
      el.appendChild(v);
      var ok = false, tentouPartes = false, timer = null;
      var tocar = function () { var pr = v.play(); if (pr && pr.catch) pr.catch(function () {}); };
      var pronto = function () {
        if (ok) return;
        ok = true; clearTimeout(timer);
        v.style.opacity = '1';
        el.classList.add('rodando');
        status.textContent = '🔇 Toque para ouvir';
        if (visivel) visivel.observe(el);
        tocar();
      };
      var desistir = function () {
        if (ok) return;
        clearTimeout(timer);
        v.remove(); status.textContent = 'Toque para assistir no Drive';
      };
      var porPartes = function () {
        if (ok || tentouPartes) return;
        tentouPartes = true; clearTimeout(timer);
        status.textContent = 'Carregando vídeo…';
        var V = baixarVideo(idx, el);
        var usar = function (url) { v.src = url; v.load(); timer = setTimeout(desistir, 15000); };
        if (V.url) usar(V.url); else { V.aoTerminar = usar; V.aoFalhar = desistir; }
      };
      setTimeout(desistir, 60000); // limite geral: sem vídeo em 1 minuto, fica o link para o Drive
      v.addEventListener('playing', pronto);
      v.addEventListener('loadeddata', function () { tocar(); setTimeout(pronto, 600); });
      v.addEventListener('error', function () { if (!tentouPartes) porPartes(); else desistir(); });
      if (m) {
        v.src = 'https://drive.google.com/uc?export=download&id=' + m[1];
        timer = setTimeout(porPartes, 10000); // o Drive não respondeu a tempo: tenta pelo Apps Script
      } else {
        porPartes();
      }
    };
    if (!temIO) { slides.forEach(iniciar); return; }
    // observa o post inteiro: os cards escondidos ao lado começam a carregar junto com o primeiro
    var grupos = [];
    slides.forEach(function (sl) {
      var alvo = sl.closest('.ig, .tk-fotos') || sl;
      var g = grupos.filter(function (x) { return x.alvo === alvo; })[0];
      if (!g) { g = { alvo: alvo, slides: [] }; grupos.push(g); }
      g.slides.push(sl);
    });
    var perto = new IntersectionObserver(function (ents) {
      ents.forEach(function (en) {
        if (!en.isIntersecting) return;
        perto.unobserve(en.target);
        grupos.forEach(function (g) { if (g.alvo === en.target) g.slides.forEach(iniciar); });
      });
    }, { rootMargin: '400px' });
    grupos.forEach(function (g) { perto.observe(g.alvo); });
  }

  function tocarVideo(idx) {
    var V = VIDEOS[idx], cel = V.cel, aviso = cel.querySelector('.rl-carregando');
    var v = cel.querySelector('video');
    if (!v) { v = document.createElement('video'); v.controls = true; v.playsInline = true; v.setAttribute('playsinline', ''); cel.appendChild(v); }
    if (v.src !== V.url) v.src = V.url;
    cel.classList.add('tocando'); aviso.hidden = true;
    var pr = v.play(); if (pr && pr.catch) pr.catch(function () {});
  }
  function carregarVideo(idx, cel) {
    var V = baixarVideo(idx, cel);
    V.querTocar = true;
    if (V.url) { tocarVideo(idx); return; }
    var aviso = cel.querySelector('.rl-carregando');
    aviso.hidden = false;
    aviso.textContent = V.total ? 'Carregando o vídeo… ' + Math.min(99, Math.round(V.recebido / V.total * 100)) + '%' : 'Carregando o vídeo…';
  }
  // Começa a baixar o vídeo quando o reels aparece na tela (antes do cliente tocar no play)
  function ligarVideos() {
    var botoes = document.querySelectorAll('[data-video]');
    if (!botoes.length) return;
    if (!('IntersectionObserver' in window)) return;
    var io = new IntersectionObserver(function (ents) {
      ents.forEach(function (en) {
        if (!en.isIntersecting) return;
        io.unobserve(en.target);
        var b = en.target.querySelector('[data-video]');
        if (b) baixarVideo(Number(b.dataset.video), en.target);
      });
    }, { rootMargin: '600px 0px' });
    botoes.forEach(function (b) { io.observe(b.closest('.cel')); });
  }

  // ---------- stories: o texto sempre cabe na tela (diminui a letra até caber) ----------
  function ajustarTextosStories() {
    document.querySelectorAll('.story .cel').forEach(function (cel) {
      var tx = cel.querySelector('.st-texto'), sobre = cel.querySelector('.st-sobre');
      if (!tx || !sobre) return;
      // o texto ocupa no máximo 1/4 da altura da tela (a letra diminui até caber)
      var largura = cel.clientWidth, limite = cel.clientHeight * 0.25;
      var tam = largura * (tx.classList.contains('longo') ? 0.034 : 0.042), min = largura * 0.016;
      tx.style.fontSize = tam + 'px';
      var voltas = 0;
      while (tx.scrollHeight > limite && tam > min && voltas < 80) {
        tam -= 0.5; tx.style.fontSize = tam + 'px'; voltas++;
      }
    });
  }

  // ---------- fotos enviadas pelo cliente ----------
  function reduzirImagem(arquivo) {
    return new Promise(function (ok) {
      var leitor = new FileReader();
      leitor.onload = function () {
        var img = new Image();
        img.onload = function () {
          var w = img.naturalWidth, h = img.naturalHeight, k = Math.min(1, 2400 / Math.max(w, h));
          var cv = document.createElement('canvas'); cv.width = Math.round(w * k); cv.height = Math.round(h * k);
          cv.getContext('2d').drawImage(img, 0, 0, cv.width, cv.height);
          try { ok(cv.toDataURL('image/jpeg', 0.86)); } catch (e) { ok(leitor.result); }
        };
        img.onerror = function () { ok(leitor.result); }; // formato que o navegador não abre: envia como está
        img.src = leitor.result;
      };
      leitor.onerror = function () { ok(null); };
      leitor.readAsDataURL(arquivo);
    });
  }
  document.addEventListener('change', function (e) {
    if (!e.target.matches('[data-anexo]')) return;
    var input = e.target, chave = input.closest('.dec').dataset.chave;
    var arquivos = [].slice.call(input.files || []).slice(0, 10);
    input.value = '';
    if (!arquivos.length) return;
    if (D.previa) { avisar('Na prévia o envio de fotos fica desativado.'); return; }
    var r = R[chave] || {};
    R[chave] = { d: 'ajuste', c: r.c || '', trechos: r.trechos || [], anexos: r.anexos || [], sujo: true };
    ENVIANDO[chave] = (ENVIANDO[chave] || 0) + arquivos.length;
    pintarDecisao(chave); atualizarProgresso(); salvarRascunho();
    arquivos.forEach(function (arq) {
      reduzirImagem(arq).then(function (dataUrl) {
        var fim = function () { ENVIANDO[chave]--; pintarDecisao(chave); salvarRascunho(); };
        if (!dataUrl) { fim(); avisar('Não consegui ler "' + arq.name + '".'); return; }
        google.script.run
          .withSuccessHandler(function (res) { R[chave].anexos.push(res.nome); R[chave].sujo = true; fim(); avisar('Foto enviada'); })
          .withFailureHandler(function (err) { fim(); avisar((err && err.message) || 'Não foi possível enviar a foto. Tente de novo.'); })
          .enviarFoto(D.token, chave, arq.name, dataUrl);
      });
    });
  });

  // ---------- comentários em trechos ----------
  // Descobre a frase que o cliente tocou no texto da matéria
  function fraseNoToque(el, e) {
    var orig = (el.dataset.orig || '').replace(/\\s+/g, ' ');
    var no = null, pos = 0;
    if (document.caretRangeFromPoint) { var rg = document.caretRangeFromPoint(e.clientX, e.clientY); if (rg) { no = rg.startContainer; pos = rg.startOffset; } }
    else if (document.caretPositionFromPoint) { var cp = document.caretPositionFromPoint(e.clientX, e.clientY); if (cp) { no = cp.offsetNode; pos = cp.offset; } }
    var frases = frasesDe([orig]);
    if (!no || no.nodeType !== 3) return frases.length === 1 ? frases[0] : '';
    // posição do toque dentro do texto original
    var antes = '', w = document.createTreeWalker(el, NodeFilter.SHOW_TEXT), t;
    while ((t = w.nextNode())) {
      if (t.parentNode && t.parentNode.tagName === 'SUP') continue; // números dos comentários
      if (t === no) { antes += t.nodeValue.slice(0, pos); break; }
      antes += t.nodeValue;
    }
    var ix = antes.replace(/\\s+/g, ' ').length, ini = 0;
    for (var k = 0; k < frases.length; k++) {
      var at = orig.indexOf(frases[k], ini);
      if (at < 0) continue;
      if (ix <= at + frases[k].length) return frases[k];
      ini = at + frases[k].length;
    }
    return frases[frases.length - 1] || '';
  }

  function abrirFormTrecho(chave, texto) {
    var dec = document.querySelector('.dec[data-chave="' + chave + '"]');
    if (!dec) return;
    var r = R[chave] || {};
    if (r.d !== 'ajuste') { R[chave] = { d: 'ajuste', c: r.c || '', trechos: r.trechos || [], sujo: true }; pintarDecisao(chave); atualizarProgresso(); salvarRascunho(); }
    var ft = dec.querySelector('.form-trecho');
    if (!ft) return;
    ft.hidden = false; ft._confirmou = false;
    ft.querySelector('.citado').textContent = texto;
    var ta = ft.querySelector('.com-trecho'); ta.value = ''; ft.querySelector('.cont .n').textContent = 0;
    ft.querySelector('.aviso-reescrita').hidden = true;
    var sec = dec.closest('.peca');
    if (sec && sec.classList.contains('so-leitura')) { sec.classList.remove('so-leitura'); var bl = sec.querySelector('[data-leitura]'); if (bl) { bl.setAttribute('aria-pressed', 'false'); bl.textContent = '👁 Ler sem os botões'; } }
    if (!(sec && sec.classList.contains('peca-site'))) ft.scrollIntoView({ behavior: 'smooth', block: 'center' });
    setTimeout(function () { ta.focus({ preventScroll: true }); }, 350);
  }
  function adicionarTrecho(chave) {
    var dec = document.querySelector('.dec[data-chave="' + chave + '"]'), ft = dec.querySelector('.form-trecho');
    var trecho = ft.querySelector('.citado').textContent.replace(/\\s+/g, ' ').trim();
    var com = ft.querySelector('.com-trecho').value.trim();
    var todos = (TXTS[chave] || []).join('\\n');
    if (!com) { ft.querySelector('.com-trecho').classList.add('erro'); ft.querySelector('.com-trecho').focus(); return; }
    if (!trecho || todos.replace(/\\s+/g, ' ').indexOf(trecho) < 0) {
      avisar('O trecho precisa ser igual ao texto. Você pode apagar palavras das pontas, mas não reescrever.');
      return;
    }
    if (pareceReescrita(com, trecho) && !ft._confirmou) { ft.querySelector('.aviso-reescrita').hidden = false; ft._confirmou = true; return; }
    R[chave].trechos = (R[chave].trechos || []).concat([{ t: trecho, c: com.slice(0, LIMITE) }]);
    R[chave].d = 'ajuste'; R[chave].sujo = true;
    ft.hidden = true;
    pintarDecisao(chave); salvarRascunho(); atualizarProgresso(); ajustarTextosStories();
    avisar('Comentário adicionado');
  }
  // Seleção de palavras direto no texto → botão "Comentar este trecho"
  var selT;
  document.addEventListener('selectionchange', function () {
    clearTimeout(selT);
    selT = setTimeout(function () {
      var bs = $('btn-comentar-sel'), sel = window.getSelection();
      if (!sel || !sel.rangeCount || sel.isCollapsed) { bs.hidden = true; return; }
      var no = function (n) { return n && (n.nodeType === 1 ? n : n.parentElement); };
      var a = no(sel.anchorNode) && no(sel.anchorNode).closest('[data-comentavel]');
      var f = no(sel.focusNode) && no(sel.focusNode).closest('[data-comentavel]');
      var txt = sel.toString().replace(/\\s+/g, ' ').trim();
      if (!a || a !== f || txt.length < 2) { bs.hidden = true; return; }
      var rect = sel.getRangeAt(0).getBoundingClientRect();
      // completa palavras cortadas pela seleção
      var orig = a.dataset.orig.replace(/\\s+/g, ' '), ix = orig.indexOf(txt);
      if (ix >= 0) {
        var ini = ix, fim = ix + txt.length;
        while (ini > 0 && /\\S/.test(orig[ini - 1])) ini--;
        while (fim < orig.length && /\\S/.test(orig[fim])) fim++;
        txt = orig.slice(ini, fim).replace(/^[“"'(]+|[,;:”"')]+$/g, '');
      }
      bs._chave = a.dataset.comentavel; bs._texto = txt;
      bs.hidden = false;
      var w = bs.offsetWidth || 200;
      bs.style.left = Math.max(12, Math.min(window.innerWidth - w - 12, rect.left + rect.width / 2 - w / 2)) + 'px';
      bs.style.top = Math.min(window.innerHeight - 140, rect.bottom + 12) + 'px';
    }, 180);
  });

  // contadores dos stories e do carrossel
  function ligarRolagens() {
    document.querySelectorAll('[data-fileira]').forEach(function (f) {
      var cont = f.parentNode.querySelector('[data-cont]');
      if (!cont) return;
      var total = f.children.length;
      f.addEventListener('scroll', function () {
        var w = f.children[0].getBoundingClientRect().width + 18;
        var i = Math.min(total, Math.round(f.scrollLeft / w) + 1);
        cont.textContent = i + ' / ' + total;
      }, { passive: true });
    });
    document.querySelectorAll('[data-carrossel]').forEach(function (c) {
      var w = c.parentNode, total = c.children.length;
      if (total < 2) return;
      var cont = w.querySelector('[data-cont]'), pts = w.parentNode.querySelectorAll('.ig-pontos i');
      var esq = w.querySelector('[data-seta="-1"]'), dir = w.querySelector('[data-seta="1"]');
      var lista = c.closest('.peca').querySelectorAll('[data-card]');
      var atual = -1;
      var atualizar = function () {
        var i = Math.round(c.scrollLeft / c.clientWidth);
        if (i === atual) return;
        atual = i;
        cont.textContent = (i + 1) + '/' + total;
        pts.forEach(function (p, k) { p.classList.toggle('on', k === i); });
        esq.hidden = i === 0; dir.hidden = i === total - 1;
        lista.forEach(function (l) { l.classList.toggle('atual', Number(l.dataset.card) === i); });
      };
      c.addEventListener('scroll', atualizar, { passive: true });
      atualizar();
    });
  }

  // ---------- imagens sob demanda ----------
  var fila = [], ativos = 0, prontas = {}, pedidas = {};
  function aplicar(idx) {
    document.querySelectorAll('.midia[data-img="' + idx + '"]').forEach(function (m) {
      var img = m.querySelector('img');
      if (!img || img.src === prontas[idx]) return;
      img.onload = function () { img.classList.add('ok'); m.classList.add('carregada'); proporcaoPost(m, img); };
      img.src = prontas[idx];
    });
  }
  // Post do Instagram (feed/carrossel): a moldura segue a proporção da 1ª imagem, como no app
  // (de 4:5 em pé até 1,91:1 deitada). Só corta o que o próprio Instagram cortaria.
  function proporcaoPost(m, img) {
    var sl = m.closest('.ig-slide'), cx = sl && sl.parentNode;
    if (!cx || !cx.classList.contains('ig-midia') || cx.firstElementChild !== sl || !img.naturalWidth) return;
    var r = Math.max(0.8, Math.min(1.91, img.naturalWidth / img.naturalHeight));
    cx.style.aspectRatio = r.toFixed(4);
  }
  function falhou(idx, msg) {
    pedidas[idx] = false;
    document.querySelectorAll('.midia[data-img="' + idx + '"]').forEach(function (m) {
      m.classList.add('falhou');
      m.querySelector('.ph').textContent = (msg || 'Não carregou') + ' · toque para tentar de novo';
    });
  }
  function bombear() {
    while (ativos < 3 && fila.length) {
      (function (lote) {
        ativos++;
        google.script.run
          .withSuccessHandler(function (res) {
            ativos--;
            lote.forEach(function (idx) {
              var r = res && res[idx];
              if (r && r.src) { prontas[idx] = r.src; aplicar(idx); } else falhou(idx, r && r.erro);
            });
            bombear();
          })
          .withFailureHandler(function (err) { ativos--; lote.forEach(function (idx) { falhou(idx, err && err.message); }); bombear(); })
          .obterImagens(D.token, lote);
      })(fila.splice(0, ativos === 0 && fila.length > 2 ? 2 : 4)); // o primeiro lote é pequeno, para as primeiras imagens aparecerem logo
    }
  }
  function pedirImagem(idx, primeiro) {
    if (prontas[idx]) return aplicar(idx);
    if (pedidas[idx]) return;
    pedidas[idx] = true;
    if (primeiro) fila.unshift(idx); else fila.push(idx);
    bombear();
  }
  function carregarSecao(sec) {
    sec.querySelectorAll('.midia[data-img]').forEach(function (m) { pedirImagem(Number(m.dataset.img)); });
  }
  function ligarImagens() {
    if (D.logo != null) pedirImagem(D.logo, true);
    var secs = document.querySelectorAll('.peca');
    if (!('IntersectionObserver' in window)) { secs.forEach(carregarSecao); return; }
    var io = new IntersectionObserver(function (ents) {
      ents.forEach(function (en) { if (en.isIntersecting) { carregarSecao(en.target); io.unobserve(en.target); } });
    }, { rootMargin: '900px 0px' });
    secs.forEach(function (s) { io.observe(s); });
  }

  // ---------- envio ----------
  var avisoT;
  function avisar(msg) { var a = $('aviso'); a.textContent = msg; a.hidden = false; clearTimeout(avisoT); avisoT = setTimeout(function () { a.hidden = true; }, 3200); }

  function irPara(el) { if (el) el.scrollIntoView({ behavior: 'smooth', block: 'center' }); }

  var enviandoAgora = false;
  function botoesEnviando(sim) {
    var b1 = $('btn-enviar'), b2 = $('btn-enviar-fim');
    if (b1) { b1.disabled = sim; b1.textContent = sim ? 'Enviando…' : 'Enviar respostas'; }
    if (b2) { b2.disabled = sim; b2.textContent = sim ? 'Enviando…' : 'Enviar respostas para a equipe'; }
  }
  function enviar(forcar) {
    if (enviandoAgora) return; // já está enviando: ignora o segundo clique
    if (D.previa) { avisar('Na prévia o envio fica desativado.'); return; }
    if (Object.keys(ENVIANDO).some(function (k) { return ENVIANDO[k] > 0; })) { avisar('Espere as fotos terminarem de enviar.'); return; }
    var nome = $('nome').value.trim();
    if (!nome) {
      registrarTentativa('não preencheu o nome');
      $('nome').classList.add('erro'); $('nome-msg').hidden = false;
      irPara($('nome')); setTimeout(function () { $('nome').focus({ preventScroll: true }); }, 400);
      return;
    }
    var semTexto = ITENS.filter(function (i) { return !siteDoc(i.peca) && R[i.chave] && R[i.chave].d === 'ajuste' && !String(R[i.chave].c || '').trim() && !(R[i.chave].trechos || []).length && !(R[i.chave].anexos || []).length; });
    if (semTexto.length) {
      registrarTentativa('marcou ✏️ Ajustar sem escrever o comentário em ' + semTexto.map(function (i) { return 'Peça ' + i.peca.num + ' – ' + i.rotulo; }).join(', '));
      var ta = document.querySelector('.dec[data-chave="' + semTexto[0].chave + '"] textarea.geral');
      ta.classList.add('erro'); irPara(ta); setTimeout(function () { ta.focus({ preventScroll: true }); }, 400);
      avisar('Comente um trecho ou escreva o comentário geral em ' + semTexto[0].rotulo + ' (Peça ' + semTexto[0].peca.num + ')');
      return;
    }
    var faltam = ITENS.filter(function (i) { return !(R[i.chave] && R[i.chave].d); });
    if (faltam.length && !forcar) {
      var nomesF = faltam.map(function (i) { return 'Peça ' + i.peca.num + ' – ' + i.rotulo; });
      registrarTentativa('faltou avaliar ' + (nomesF.length > 4 ? nomesF.length + ' itens: ' + nomesF.slice(0, 4).join(', ') + ' e mais ' + (nomesF.length - 4) : nomesF.join(', ')));
      abrirFaltam(faltam); return;
    }
    var respostas = respostasParaEnviar();
    if (!respostas.length) { avisar('Suas respostas anteriores já foram recebidas. Nada novo para enviar.'); return; }

    clearTimeout(timerRasc);
    enviandoAgora = true; botoesEnviando(true);
    google.script.run
      .withSuccessHandler(function (res) {
        enviandoAgora = false; botoesEnviando(false);
        respostas.forEach(function (r) { if (R[r.chave]) R[r.chave].sujo = false; });
        apagar(CHAVE_RASCUNHO); rascunho = {}; clearTimeout(timerRasc); ultimoRasc = '';
        $('resumo').innerHTML = res.resumoHtml;
        var zap = $('btn-zap');
        if (res.whatsUrl) { zap.href = res.whatsUrl; zap.hidden = false; } else zap.hidden = true;
        $('obrigado').hidden = false; $('obrigado').scrollTop = 0;
        document.body.style.overflow = 'hidden';
      })
      .withFailureHandler(function (err) {
        enviandoAgora = false; botoesEnviando(false);
        avisar((err && err.message) || 'Não foi possível enviar. Confira a internet e tente de novo.');
        registrarTentativa('erro ao enviar: ' + ((err && err.message) || 'sem conexão'));
      })
      .enviarResposta(D.token, { nome: nome, respostas: respostas, parcial: !!forcar && faltam.length > 0 });
  }

  function abrirFaltam(faltam) {
    var soTelas = faltam.every(function (i) { return /^Tela/.test(i.rotulo); });
    var n = faltam.length;
    $('faltam-tit').textContent = 'Falta' + (n > 1 ? 'm ' : ' ') + n + ' ' + (soTelas ? (n > 1 ? 'telas' : 'tela') : (n > 1 ? 'itens' : 'item')) + ' para avaliar';
    $('faltam-desc').textContent = 'Ainda falta marcar ✅ Aprovado ou ✏️ Ajustar em:';
    var grupos = {};
    faltam.forEach(function (i) { var k = 'Peça ' + i.peca.num + ' – ' + i.peca.tipoNome; (grupos[k] = grupos[k] || []).push(i.rotulo); });
    $('faltam-lista').innerHTML = Object.keys(grupos).map(function (k) { return '<li><b style="color:var(--tinta)">' + esc(k) + ':</b> ' + esc(grupos[k].join(', ')) + '</li>'; }).join('');
    $('janela-faltam').hidden = false;
    $('janela-faltam')._primeira = faltam[0];
    $('btn-voltar-avaliar').focus();
  }

  $('btn-enviar').addEventListener('click', function () { enviar(false); });
  $('btn-enviar-fim').addEventListener('click', function () { enviar(false); });
  window.addEventListener('beforeunload', function (e) {
    if (D.previa || !Object.keys(R).some(function (k) { return R[k].sujo && R[k].d; })) return;
    e.preventDefault(); e.returnValue = ''; // o navegador pergunta se quer mesmo sair sem enviar
  });
  document.addEventListener('visibilitychange', function () { if (document.visibilityState === 'hidden') { clearTimeout(timerRasc); enviarRascunhoServidor(); } });
  if ($('nome')) $('nome').addEventListener('change', function () { agendarRascunhoServidor(false); });
  $('btn-enviar-parcial').addEventListener('click', function () { $('janela-faltam').hidden = true; enviar(true); });
  $('btn-voltar-avaliar').addEventListener('click', function () {
    var j = $('janela-faltam'); j.hidden = true;
    if (j._primeira) irPara(document.querySelector('.dec[data-chave="' + j._primeira.chave + '"]'));
  });
  $('janela-faltam').addEventListener('click', function (e) { if (e.target === this) this.hidden = true; });
  $('btn-voltar').addEventListener('click', function () { $('obrigado').hidden = true; document.body.style.overflow = ''; });
  document.addEventListener('keydown', function (e) { if (e.key === 'Escape') $('janela-faltam').hidden = true; });

  // ---------- início ----------
  if (D.previa) { $('faixa-previa').hidden = false; }
  // Fonte dos stories conforme a revista
  montarTopo();
  montarPecas();
  if (D.sistema) $('versao-sis').textContent = 'versão ' + D.sistema;
  ligarRolagens();
  ligarVideosAuto();
  ligarImagens();
  ajustarTextosStories();
  // quando as fontes terminam de carregar, recalcula o tamanho do texto dos stories
  if (document.fonts && document.fonts.ready) document.fonts.ready.then(ajustarTextosStories);
  window.addEventListener('resize', function () { clearTimeout(window._ajT); window._ajT = setTimeout(ajustarTextosStories, 200); });
  // Se há telas alteradas, mostra um aviso no topo
  var alteradas = D.pecas.reduce(function (n, p) {
    return n + p.telas.filter(function (t) { return t.item && t.item.alterado; }).length + (p.post && p.post.item && p.post.item.alterado ? 1 : 0);
  }, 0);
  if (alteradas) {
    var aviso = document.createElement('div');
    aviso.className = 'ed-grade ed-pilha ed-aviso';
    aviso.innerHTML = '<div class="ed-rot">Material atualizado</div><p>' + alteradas + (alteradas > 1 ? ' itens foram alterados' : ' item foi alterado') + ' depois da sua última resposta. ' + (alteradas > 1 ? 'Eles estão marcados' : 'Ele está marcado') + ' com “Alterado em…”. Avalie de novo e toque em Enviar respostas.</p>';
    $('topo').insertBefore(aviso, $('topo').querySelector('.instrucao'));
  }
})();
</script>
</body>
</html>
`;

const HTML_IMPRESSAO = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<base target="_top">
<meta charset="utf-8">
<meta name="robots" content="noindex, nofollow">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500;600&family=Hanken+Grotesk:wght@400;600;700&display=swap">
<style>
/* Versão para imprimir / salvar em PDF (A4) */
:root { --tinta: #111; --suave: #6B6863; --linha: #E2DED7; --serif: "Cormorant Garamond", Georgia, serif; --sans: "Hanken Grotesk", Arial, sans-serif; }
* { box-sizing: border-box; }
[hidden] { display: none !important; }
body { margin: 0; background: #F1EFEB; color: var(--tinta); font: 13px/1.5 var(--sans); -webkit-print-color-adjust: exact; print-color-adjust: exact; }
.controle { position: sticky; top: 0; z-index: 5; background: var(--tinta); color: #fff; padding: 12px 16px; display: flex; flex-wrap: wrap; gap: 10px 16px; align-items: center; justify-content: center; font-size: 14px; }
.controle button { background: #fff; color: var(--tinta); border: 0; padding: 9px 16px; font: 600 14px var(--sans); cursor: pointer; }
.controle button[disabled] { opacity: .5; cursor: default; }
.controle small { opacity: .8; }
.folha { background: #fff; width: 210mm; max-width: 100%; min-height: 297mm; margin: 18px auto; padding: 16mm 15mm; box-shadow: 0 4px 18px rgba(0,0,0,.08); }
.capa { display: grid; align-content: space-between; }
.capa .logo img { max-height: 60px; max-width: 240px; object-fit: contain; }
.eyebrow { font-size: 10px; letter-spacing: .2em; text-transform: uppercase; font-weight: 700; color: var(--suave); }
h1 { font-family: var(--serif); font-weight: 500; font-size: 54px; line-height: 1; margin: 10px 0 0; }
h1 small { display: block; font-family: var(--sans); font-size: 18px; font-weight: 600; margin-bottom: 10px; }
.dados { display: grid; grid-template-columns: repeat(2, 1fr); gap: 14px 24px; border-top: 1px solid var(--tinta); padding-top: 16px; }
.dados div b { display: block; font-size: 10px; letter-spacing: .16em; text-transform: uppercase; color: var(--suave); }
.dados div span { font-size: 15px; }
h2 { font-family: var(--serif); font-weight: 500; font-size: 34px; margin: 0 0 4px; }
.passos { font-size: 14px; padding-left: 18px; }
.passos li { margin-bottom: 8px; }
.grade { display: grid; grid-template-columns: repeat(3, 1fr); gap: 10mm 6mm; margin-top: 8mm; }
.grade.c2 { grid-template-columns: repeat(2, 1fr); }
.tela { break-inside: avoid; page-break-inside: avoid; display: grid; gap: 6px; align-content: start; }
.tag { justify-self: start; background: var(--tinta); color: #fff; font-weight: 700; font-size: 11px; padding: 2px 8px; }
.img { width: 100%; background: #EEECE8; border-radius: 10px; overflow: hidden; border: 3px solid var(--tinta); }
.img.v { aspect-ratio: 9 / 16; } .img.h { aspect-ratio: 16 / 9; border-radius: 2px; border-width: 1px; } .img.q { aspect-ratio: 4 / 5; border-radius: 2px; border-width: 1px; }
.img img { width: 100%; height: 100%; object-fit: cover; display: block; }
.txt { font-size: 11.5px; white-space: pre-wrap; overflow-wrap: anywhere; }
.bloco { border: 1px solid var(--linha); padding: 10px 12px; white-space: pre-wrap; overflow-wrap: anywhere; font-size: 12.5px; break-inside: avoid; margin-top: 6mm; }
.bloco b { display: block; font-size: 9.5px; letter-spacing: .16em; text-transform: uppercase; color: var(--suave); margin-bottom: 3px; }
.lado { display: grid; grid-template-columns: 70mm 1fr; gap: 8mm; margin-top: 8mm; align-items: start; }
.lado .bloco:first-child { margin-top: 0; }
.caixa { display: inline-block; width: 12px; height: 12px; border: 1.5px solid var(--tinta); vertical-align: -2px; margin-right: 4px; }
.marcar { font-size: 10.5px; color: var(--suave); }
@page { size: A4; margin: 0; }
@media print {
  body { background: #fff; }
  .controle { display: none; }
  .folha { margin: 0; box-shadow: none; width: auto; min-height: 0; break-after: page; page-break-after: always; }
  .folha:last-child { break-after: auto; page-break-after: auto; }
}
@media (max-width: 700px) { .folha { padding: 20px 16px; min-height: 0; } .grade { grid-template-columns: repeat(2, 1fr); } .lado { grid-template-columns: 1fr; } h1 { font-size: 40px; } }
</style>
</head>
<body>
<script type="application/json" id="dados"><?!= dadosJson ?></script>
<div class="controle">
  <span id="status">Carregando imagens…</span>
  <button type="button" id="imprimir" disabled>Imprimir / Salvar PDF</button>
  <small>Se o botão não abrir a impressão, use o menu do navegador → Imprimir → Salvar como PDF.</small>
</div>
<div id="doc"></div>
<script>
(function () {
  var D = JSON.parse(document.getElementById('dados').textContent), P = D.projeto;
  var esc = function (s) { return String(s == null ? '' : s).replace(/[&<>"']/g, function (c) { return { '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;', "'": '&#39;' }[c]; }); };
  var img = function (idx, forma) { return '<div class="img ' + forma + '">' + (idx == null ? '' : '<img data-img="' + idx + '" alt="">') + '</div>'; };
  var marcar = '<div class="marcar"><span class="caixa"></span>Aprovado &nbsp; <span class="caixa"></span>Ajustar</div>';
  var h = '';

  // Capa
  h += '<section class="folha capa"><div>' + (D.logo != null ? '<div class="logo"><img data-img="' + D.logo + '" alt=""></div>' : '') + '</div>' +
    '<div><div class="eyebrow">' + esc(D.topo || 'Aprovação de conteúdos') + '</div><h1>' + (P.cliente ? '<small>' + esc(P.cliente) + '</small>' : '') + esc(P.acao) + '</h1></div>' +
    '<div class="dados">' +
    (P.versao ? '<div><b>Versão</b><span>' + esc(P.versao) + '</span></div>' : '') +
    '<div><b>Aprovar até</b><span>' + esc(P.prazo || '—') + '</span></div>' +
    '<div><b>Veiculação</b><span>' + esc(P.veiculacao || '—') + '</span></div>' +
    '<div><b>Atualizado em</b><span>' + esc(D.atualizado || '—') + '</span></div>' +
    '<div><b>Perfil</b><span>' + esc(P.perfil) + (P.parceria ? (P.collab ? ' e ' + esc(P.parceria) + ' (collab)' : ' · Parceria paga com ' + esc(P.parceria)) : '') + '</span></div>' +
    '<div><b>Peças</b><span>' + D.pecas.map(function (p) { return p.tipoNome; }).join(', ') + '</span></div>' +
    '</div>' + (P.mudou ? '<div class="bloco"><b>O que mudou nesta versão</b>' + esc(P.mudou) + '</div>' : '') + '</section>';

  // Como aprovar
  h += '<section class="folha"><div class="eyebrow">Antes de começar</div><h2>Como aprovar</h2><ol class="passos">' +
    '<li>O jeito mais rápido é pelo link de aprovação, no celular: marque ✅ Aprovado ou ✏️ Ajustar em cada tela e toque em <b>Enviar resposta</b>.</li>' +
    '<li>Se preferir este PDF, indique para cada tela se está aprovada ou o que precisa ajustar, citando o número da peça e da tela (ex.: “Peça 1, Tela 3: trocar a frase”).</li>' +
    '<li>Envie suas observações para ' + esc(P.responsavel || 'a equipe') + (P.prazo ? ' até <b>' + esc(P.prazo) + '</b>' : '') + '.</li></ol></section>';

  D.pecas.forEach(function (p) {
    h += '<section class="folha"><div class="eyebrow">Peça ' + p.num + '</div><h2>' + esc(p.tipoNome) + '</h2>' + (p.titulo && p.titulo.toLowerCase() !== p.tipoNome.toLowerCase() ? '<div>' + esc(p.titulo) + '</div>' : '');
    var post = p.post || {};
    if (p.tipo === 'site' && p.site) {
      var S = p.site;
      h += '<div class="bloco"><b>Título e linha fina</b><span style="font-size:18px;font-weight:700">' + esc(S.titulo) + '</span>\\n' + esc(S.linhaFina) + '</div>' + marcar;
      if (S.capa) h += '<div class="tela" style="margin-top:6mm"><span class="tag">Imagem de capa</span><div class="img" style="border-width:1px;border-radius:2px">' + (S.capa.img == null ? '' : '<img data-img="' + S.capa.img + '" alt="" style="height:auto">') + '</div>' + (S.capa.legenda ? '<div class="txt">' + esc(S.capa.legenda) + '</div>' : '') + marcar + '</div>';
      S.blocos.forEach(function (b) {
        if (b.tipo === 'img') h += '<div class="tela" style="margin-top:6mm"><span class="tag">' + esc(b.item.rotulo) + '</span><div class="img" style="border-width:1px;border-radius:2px;width:70%"><img data-img="' + b.img + '" alt="" style="height:auto"></div>' + (b.legenda ? '<div class="txt">' + esc(b.legenda) + '</div>' : '') + marcar + '</div>';
        else h += '<div class="bloco"><b>' + esc(b.item.rotulo) + '</b>' + (b.inter ? '<strong>' + esc(b.inter) + '</strong>\\n' : '') + esc(b.texto) + '</div>' + marcar;
      });
    } else if (p.tipo === 'stories' || p.tipo === 'carrossel' || p.tipo === 'instazine' || p.fotos) {
      h += '<div class="grade' + (p.tipo === 'carrossel' || p.tipo === 'instazine' ? ' c2' : '') + '">';
      p.telas.forEach(function (t) {
        h += '<div class="tela"><span class="tag">' + esc(t.rotulo) + '</span>' + img(t.img, p.tipo === 'carrossel' || p.tipo === 'instazine' ? 'q' : 'v') +
          (t.videoUrl ? '<div class="txt">▶ Vídeo: ' + esc(t.videoUrl) + '</div>' : '') + (t.texto ? '<div class="txt">' + esc(t.texto) + '</div>' : '') + ((t.link || t.linkTexto) ? '<div class="txt">🔗 Sticker de link: ' + esc(t.linkTexto || t.link) + '</div>' : '') + (t.item ? marcar : '') + '</div>';
      });
      h += '</div>';
      if (post.legenda) h += '<div class="bloco"><b>Legenda</b>' + esc(post.legenda) + '</div>' + (p.tipo === 'carrossel' || p.tipo === 'instazine' || p.fotos ? marcar : '');
    } else {
      h += '<div class="lado"><div class="tela">' + img(post.img, (p.tipo === 'reels' || p.tipo === 'tiktok') ? 'v' : p.tipo === 'youtube' ? 'h' : 'q') + marcar + '</div><div>';
      if (post.titulo) h += '<div class="bloco"><b>Título</b>' + esc(post.titulo) + '</div>';
      if (post.videoUrl) h += '<div class="bloco"><b>Vídeo</b>' + esc(post.videoUrl) + '</div>';
      if (post.capa) h += '<div class="bloco"><b>Texto da capa</b>' + esc(post.capa) + '</div>';
      if (post.legenda) h += '<div class="bloco"><b>Legenda</b>' + esc(post.legenda) + '</div>';
      if (post.video) h += '<div class="bloco"><b>Vídeo</b>' + esc(post.video) + '</div>';
      if (post.link) h += '<div class="bloco"><b>Link</b>' + esc(post.link) + '</div>';
      h += '</div></div>';
    }
    h += '</section>';
  });
  document.getElementById('doc').innerHTML = h;

  // Carrega todas as imagens (3 de cada vez) antes de liberar a impressão
  var imgs = [].slice.call(document.querySelectorAll('img[data-img]'));
  var ids = imgs.map(function (i) { return i.dataset.img; }).filter(function (v, i, a) { return a.indexOf(v) === i; });
  var feitas = 0, fila = ids.slice(), st = document.getElementById('status'), btn = document.getElementById('imprimir');
  function fim() {
    feitas++;
    st.textContent = feitas < ids.length ? 'Carregando imagens… ' + feitas + ' de ' + ids.length : 'Pronto para imprimir';
    if (feitas >= ids.length) btn.disabled = false;
    proxima();
  }
  function proxima() {
    var idx = fila.shift();
    if (idx == null) return;
    google.script.run
      .withSuccessHandler(function (src) { imgs.forEach(function (i) { if (i.dataset.img === idx) i.src = src; }); fim(); })
      .withFailureHandler(fim)
      .obterImagem(D.token, Number(idx));
  }
  if (!ids.length) { st.textContent = 'Pronto para imprimir'; btn.disabled = false; }
  proxima(); proxima(); proxima();
  btn.addEventListener('click', function () { try { window.print(); } catch (e) { st.textContent = 'Use o menu do navegador → Imprimir → Salvar como PDF.'; } });
})();
</script>
</body>
</html>
`;

const HTML_INDISPONIVEL = `<!DOCTYPE html>
<html lang="pt-BR">
<head>
<meta charset="utf-8">
<meta name="robots" content="noindex, nofollow">
<link rel="stylesheet" href="https://fonts.googleapis.com/css2?family=Cormorant+Garamond:wght@500&family=Hanken+Grotesk:wght@400;600&display=swap">
<style>
  body { margin: 0; min-height: 100vh; display: grid; place-items: center; background: #FAF9F6; color: #111; font: 16px/1.5 "Hanken Grotesk", Arial, sans-serif; padding: 24px; box-sizing: border-box; }
  main { max-width: 440px; text-align: center; display: grid; gap: 12px; }
  .eyebrow { font-size: 11px; letter-spacing: .2em; text-transform: uppercase; font-weight: 600; color: #6B6863; }
  h1 { font-family: "Cormorant Garamond", Georgia, serif; font-weight: 500; font-size: 36px; line-height: 1.1; margin: 0; }
  p { margin: 0; color: #6B6863; }
</style>
</head>
<body>
<main>
  <div class="eyebrow"><?= topo ?></div>
  <h1><?= mensagem ?></h1>
  <p>Se você precisa deste material, fale com a pessoa que enviou o link.</p>
  <p style="font-size:11px;color:#B5B1AA;margin-top:18px">versão <?= versao ?></p>
</main>
</body>
</html>
`;
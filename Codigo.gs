/**
 * INVENTÁRIO DO GRUPO — a porta das contagens.  Versão 2026-09-16
 *
 * ESTE FICHEIRO É O SCRIPT TODO. Não deve existir mais nenhum ficheiro .gs
 * no projeto: duas cópias significam duas funções doGet, e o Google fica
 * com uma delas — normalmente a errada.
 *
 * Escreve as contagens que a app do telemóvel envia, e devolve-as ao
 * dashboard quando ele as pede.
 *
 * ------------------------------------------------------------------
 * O QUE MUDOU NESTA VERSÃO, E PORQUÊ
 *
 * A palavra-passe deixou de estar escrita aqui. Estava — e este ficheiro
 * vive num repositório público, portanto estava à vista de toda a gente,
 * ao lado do endereço que ela abre. Passa a viver nas Propriedades do
 * Script, que ficam dentro do projeto e não saem com o código.
 *
 * Há dois códigos independentes: o dos gerentes (escrever) e o do
 * dashboard (ler). Para gerar novos: correr rodarCodigos() e ler o registo.
 * ------------------------------------------------------------------
 *
 * Instalação: correr instalar() uma vez, autorizar, e depois
 * Implementar > Nova implementação > Aplicação Web
 * (Executar como: eu | Quem tem acesso: Qualquer pessoa).
 */
var XLSX_ID  = '1eMNYpi2nr2RQcceoA-9lpke50MyUzpJ8';   // INVENTARIO - Mestre.xlsx
var PASTA_ID = '1iyIUHBspvWLrW3EpmIiDgDx8Vz_YE3cY';   // pasta 02 Contagens
var NOME     = 'INVENTÁRIO — Mestre';
var VERSAO   = '2026-09-16';   // aparece na resposta; serve para saber que código está no ar

function P_(){ return PropertiesService.getScriptProperties(); }
function J_(o){ return ContentService.createTextOutput(JSON.stringify(o))
  .setMimeType(ContentService.MimeType.JSON); }

/* Os códigos, lidos das Propriedades do Script. São DOIS e independentes:
     CODIGO           a app dos gerentes: entrar e escrever contagens
     CODIGO_DASHBOARD o dashboard: ler as contagens (?o=dados)
   Assim trocar um não parte o outro, e quem tiver o dos gerentes não lê
   o inventário todo pelo endereço.
   Se faltar, rebenta de propósito: mais vale recusar do que aceitar
   qualquer pessoa por uma propriedade ter sido apagada sem ninguém ver. */
function codigo_(nome){
  var v = P_().getProperty(nome);
  if(!v) throw new Error('falta a propriedade ' + nome + ' — ver Definições do projeto');
  return normal_(v);
}

// Num telemóvel é fácil escrever em minúsculas ou sem hífenes: ignora-se isso.
function normal_(t){ return String(t === null || t === undefined ? '' : t).toUpperCase().replace(/[^0-9A-Z]/g, ''); }

function novoCodigo_(){
  // Utilities.getUuid() é aleatório a sério. 12 hexadecimais = 2^48 hipóteses,
  // contra as 10.000 de um PIN de 4 algarismos, que se esgotam em minutos.
  var v = Utilities.getUuid().replace(/-/g, '').toUpperCase().substr(0, 12);
  return v.slice(0, 4) + '-' + v.slice(4, 8) + '-' + v.slice(8);
}

/**
 * CORRER UMA VEZ: gera e guarda os dois códigos novos.
 * Os valores saem no "Registo de execução", em baixo. Copiar dali:
 *   · o dos GERENTES vai para os telemóveis;
 *   · o do DASHBOARD vai para o INVCOD do app_inventario.js.
 * Os códigos antigos deixam de funcionar assim que se implementar a versão.
 */
function rodarCodigos(){
  var gerentes = novoCodigo_();
  var dashboard = novoCodigo_();
  P_().setProperties({ CODIGO: gerentes, CODIGO_DASHBOARD: dashboard });
  Logger.log('Codigo dos GERENTES (app do telemovel): ' + gerentes);
  Logger.log('Codigo do DASHBOARD (INVCOD no app_inventario.js): ' + dashboard);
}

function instalar(){
  var ss = folha_();
  Logger.log('Folha pronta: ' + ss.getUrl());
  return ss.getUrl();
}

function folha_(){
  var id = P_().getProperty('FOLHA_ID');
  if(id){ try{ return SpreadsheetApp.openById(id); }catch(e){} }
  var r = UrlFetchApp.fetch('https://www.googleapis.com/drive/v3/files/' + XLSX_ID + '/copy', {
    method: 'post', contentType: 'application/json', muteHttpExceptions: true,
    headers: {Authorization: 'Bearer ' + ScriptApp.getOAuthToken()},
    payload: JSON.stringify({name: NOME, parents: [PASTA_ID],
      mimeType: 'application/vnd.google-apps.spreadsheet'})
  });
  var novo = JSON.parse(r.getContentText());
  if(!novo.id) throw new Error('Não deu para criar a folha: ' + r.getContentText());
  var ss = SpreadsheetApp.openById(novo.id);
  var lanc = ss.getSheetByName('Lançamentos');
  if(lanc && String(lanc.getRange(5,11).getValue()) === 'exemplo') lanc.deleteRow(5);
  P_().setProperty('FOLHA_ID', novo.id);
  return ss;
}

/* ---------------------------------------------------------------
   LEITURA — o dashboard vem aqui buscar as contagens comunicadas.

   ?o=dados&codigo=XXXX          devolve JSON
   ?o=dados&codigo=XXXX&cb=nome  devolve JSONP (nome({...}))

   O JSONP existe porque o dashboard vive noutro domínio
   (dashboard-sabio...workers.dev) e um <script> atravessa sempre,
   sem depender de o Apps Script mandar cabeçalhos CORS.

   Sem ?o=dados continua a responder o estado, como antes.

   NOTA por resolver: a palavra-passe viaja no endereço, e endereços
   ficam em históricos e registos de servidores. Resolve-se quando isto
   passar para trás do Cloudflare Access e deixar de haver palavra-passe.
   --------------------------------------------------------------- */
function doGet(e){
  var p = (e && e.parameter) || {};
  if(p.o !== 'dados'){
    var id = P_().getProperty('FOLHA_ID');
    return J_({ok:true, ligado:true, versao:VERSAO,
               folha:id ? 'https://docs.google.com/spreadsheets/d/' + id : null});
  }
  var saida;
  try{
    if(normal_(p.codigo) !== codigo_('CODIGO_DASHBOARD')) saida = {ok:false, erro:'codigo'};
    else saida = dados_();
  }catch(err){ saida = {ok:false, erro:String(err)}; }
  if(p.cb) return ContentService
    .createTextOutput(p.cb + '(' + JSON.stringify(saida) + ');')
    .setMimeType(ContentService.MimeType.JAVASCRIPT);
  return J_(saida);
}

function dados_(){
  var ss = folha_();
  var lanc = ss.getSheetByName('Lançamentos');
  var ult = lanc.getLastRow();
  var linhas = [];
  if(ult >= 5){
    var vals = lanc.getRange(5, 1, ult - 4, 11).getValues();
    for(var i = 0; i < vals.length; i++){
      var v = vals[i];
      if(!v[4]) continue;                       // sem produto = linha vazia
      linhas.push([
        d_(v[0]), String(v[1]), String(v[2]), String(v[3]), String(v[4]),
        String(v[5] || ''), v[6], String(v[7] || ''), String(v[8] || ''), d_(v[9])
      ]);
    }
  }
  /* As listas oficiais servem para o dashboard saber quantos artigos
     existem em cada armazém — sem isso não dá para dizer se uma contagem
     ficou a meio, que é a diferença entre "não há" e "não contei". */
  var listas = {};
  ss.getSheets().forEach(function(sh){
    var n = sh.getName();
    if(n.indexOf(' - ') < 0) return;
    var l = sh.getLastRow();
    listas[n] = l >= 5 ? sh.getRange(5, 2, l - 4, 1).getValues()
                           .filter(function(r){ return r[0]; }).length : 0;
  });
  return {ok:true, versao: VERSAO, lancamentos: linhas, listas: listas,
          lido: Utilities.formatDate(new Date(), 'Europe/Lisbon', "yyyy-MM-dd'T'HH:mm:ss")};
}

/* datas podem vir como Date ou como texto, conforme quem escreveu a célula */
function d_(v){
  if(v instanceof Date) return Utilities.formatDate(v, 'Europe/Lisbon', 'yyyy-MM-dd HH:mm').replace(' 00:00', '');
  return String(v || '');
}

function doPost(e){
  try{
    var d = JSON.parse(e.postData.contents);
    if(normal_(d.codigo) !== codigo_('CODIGO')) return J_({ok:false, erro:'codigo'});
    if(d.acao === 'entrar') return J_({ok:true, entrada:true});
    if(!d.linhas || !d.linhas.length) return J_({ok:false, erro:'contagem vazia'});
    var lock = LockService.getScriptLock();
    lock.waitLock(30000);
    try{ return J_(registar_(d)); } finally{ lock.releaseLock(); }
  }catch(err){ return J_({ok:false, erro:String(err)}); }
}

function registar_(d){
  var ss = folha_();
  var lanc = ss.getSheetByName('Lançamentos');
  var ult = lanc.getLastRow();
  if(ult >= 5){
    var ids = lanc.getRange(5,11,ult-4,1).getValues();
    for(var i=0;i<ids.length;i++)
      if(String(ids[i][0]) === String(d.id)) return {ok:true, duplicado:true, contados:d.contados};
  }
  var quando = Utilities.formatDate(new Date(),'Europe/Lisbon','yyyy-MM-dd HH:mm');
  var qtd_ = function(l){ return (l.quantidade === null || l.quantidade === undefined) ? l.parcelas : l.quantidade; };
  var linhas = d.linhas.map(function(l){
    return [d.data, d.armazem, d.seccao, l.categoria, l.produto, l.unidade || '',
            qtd_(l), l.observacoes || '', d.contador || '', quando, d.id];
  });
  lanc.getRange(Math.max(ult+1,5), 1, linhas.length, 11).setValues(linhas);

  var sh = ss.getSheetByName(d.armazem + ' - ' + d.seccao), novos = 0;
  if(sh){
    var ultL = Math.max(sh.getLastRow(),4), ultC = Math.max(sh.getLastColumn(),3);
    var cab = sh.getRange(4,1,1,ultC).getValues()[0], col = 0;
    for(var c=3;c<cab.length;c++){
      var v = cab[c];
      var t = (v instanceof Date) ? Utilities.formatDate(v,'Europe/Lisbon','yyyy-MM-dd') : String(v).trim();
      if(t === d.data){ col = c+1; break; }
    }
    if(!col){
      col = ultC + 1;
      sh.getRange(4,col).setNumberFormat('@').setValue(d.data).setBackground('#1f3864')
        .setFontColor('#ffffff').setFontWeight('bold').setHorizontalAlignment('center');
      sh.setColumnWidth(col,95);
    }
    var mapa = {}, arts = ultL >= 5 ? sh.getRange(5,1,ultL-4,2).getValues() : [];
    for(var r=0;r<arts.length;r++)
      if(arts[r][1]) mapa[(String(arts[r][0]).trim()+'|'+String(arts[r][1]).trim()).toLowerCase()] = r+5;
    var prox = ultL < 5 ? 5 : ultL + 1;
    d.linhas.forEach(function(l){
      var k = (String(l.categoria).trim()+'|'+String(l.produto).trim()).toLowerCase();
      var linha = mapa[k];
      if(!linha){
        linha = prox++;
        sh.getRange(linha,1,1,3).setValues([[l.categoria, l.produto, l.unidade || '']]);
        sh.getRange(linha,3).setBackground('#fff2cc');
        mapa[k] = linha; novos++;
      }
      var cel = sh.getRange(linha,col).setValue(qtd_(l)).setHorizontalAlignment('right');
      if(l.observacoes) cel.setBackground('#fff2cc').setNote(l.observacoes);
    });
  }
  return {ok:true, contados:d.linhas.length, artigosNovos:novos};
}

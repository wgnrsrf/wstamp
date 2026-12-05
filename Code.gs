// ==========================================================
// IMPAX QUALIDADE - API (Apps Script)  |  by WGNR v2.0
// O app agora fica hospedado fora do Google (para abrir sem internet)
// e envia as inspeções para cá quando houver conexão.
// ==========================================================
var PASTA_DRIVE_ID = '1d5jyavLcFyWYVyHUZaAKrbKCfIwFS6Oy'; // Pasta onde as fotos são salvas
var CHAVE          = 'IMPAX-WGNR-2026';                    // Mesma chave do index.html (troque nos dois se quiser)

var CABECALHO = ['Data/Hora', 'Obra/Setor', 'Etapa/Elemento', 'Status', 'Observações', 'Link da Foto',
                 'Cidade', 'Local', 'Coordenadas', 'Origem da Foto', 'Enviado em', 'ID'];

// ----------------------------------------------------------
// GET: teste de conexão e busca de endereço pelo GPS
//   .../exec                          -> {"ok":true}
//   .../exec?acao=geo&lat=..&lng=..   -> {"cidade":"..","local":".."}
// ----------------------------------------------------------
function doGet(e) {
  var p = (e && e.parameter) || {};
  if (p.acao === 'geo') {
    return json(getEndereco(Number(p.lat), Number(p.lng)));
  }
  return json({ ok: true, app: 'Impax Qualidade API', versao: '2.0' });
}

// ----------------------------------------------------------
// POST: recebe uma inspeção do app
// ----------------------------------------------------------
function doPost(e) {
  try {
    var dados = JSON.parse(e.postData.contents);
    if (dados.chave !== CHAVE) return json({ sucesso: false, mensagem: 'Chave de acesso inválida.' });
    return json(salvarInspecao(dados));
  } catch (erro) {
    return json({ sucesso: false, mensagem: erro.toString() });
  }
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ----------------------------------------------------------
// LOCALIZAÇÃO: GPS -> cidade e endereço
// ----------------------------------------------------------
function getEndereco(lat, lng) {
  try {
    if (!lat && !lng) return { cidade: '', local: '' };
    var resp = Maps.newGeocoder().setLanguage('pt-BR').reverseGeocode(lat, lng);
    if (!resp.results || !resp.results.length) return { cidade: '', local: '' };

    var comps = resp.results[0].address_components;
    var pega = function (tipo, curto) {
      for (var i = 0; i < comps.length; i++) {
        if (comps[i].types.indexOf(tipo) > -1) return curto ? comps[i].short_name : comps[i].long_name;
      }
      return '';
    };

    var cidade = pega('administrative_area_level_2') || pega('locality');
    var uf     = pega('administrative_area_level_1', true);
    var rua    = pega('route');
    var bairro = pega('sublocality_level_1') || pega('sublocality') || pega('neighborhood');

    return {
      cidade: cidade + (uf ? ' - ' + uf : ''),
      local: [rua, bairro].filter(String).join(', ')
    };
  } catch (e) {
    return { cidade: '', local: '', erro: e.toString() };
  }
}

// ----------------------------------------------------------
// SALVAR INSPEÇÃO (Drive + Planilha)
// ----------------------------------------------------------
function salvarInspecao(dados) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    var sheet = SpreadsheetApp.getActiveSpreadsheet().getActiveSheet();

    if (sheet.getLastRow() === 0) sheet.appendRow(CABECALHO);

    // Evita duplicar: se esta inspeção já chegou antes (reenvio após queda de sinal), não grava de novo
    if (dados.id && sheet.getLastRow() > 1) {
      var achou = sheet.getRange(2, 12, sheet.getLastRow() - 1, 1)
        .createTextFinder(dados.id).matchEntireCell(true).findNext();
      if (achou) {
        return { sucesso: true, duplicado: true, urlFoto: sheet.getRange(achou.getRow(), 6).getValue() };
      }
    }

    var dataHora = dados.dataHora ? new Date(dados.dataHora) : new Date();
    if (isNaN(dataHora.getTime())) dataHora = new Date();

    // Foto -> Drive
    var pasta = DriveApp.getFolderById(PASTA_DRIVE_ID);
    var contentType = dados.imagemBase64.substring(5, dados.imagemBase64.indexOf(';'));
    var bytes = Utilities.base64Decode(dados.imagemBase64.substr(dados.imagemBase64.indexOf(',') + 1));
    var nomeArquivo = 'INSP_' + String(dados.obra || 'Obra').replace(/[^\w\-]+/g, '_') + '_' +
      Utilities.formatDate(dataHora, 'GMT-3', 'yyyyMMdd_HHmmss') + '.jpg';
    var arquivo = pasta.createFile(Utilities.newBlob(bytes, contentType, nomeArquivo));
    arquivo.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);

    // Foi registrada sem internet? Completa cidade/local pelo GPS agora
    var cidade = dados.cidade || '', local = dados.local || '';
    if ((!cidade || !local) && dados.coordenadas) {
      var c = String(dados.coordenadas).split(',');
      var end = getEndereco(Number(c[0]), Number(c[1]));
      cidade = cidade || end.cidade;
      local = local || end.local;
    }

    sheet.appendRow([
      dataHora,
      dados.obra || '',
      dados.etapa || '',
      dados.status || '',
      dados.observacao || '',
      arquivo.getUrl(),
      cidade,
      local,
      dados.coordenadas || '',
      dados.origem || '',
      new Date(),
      dados.id || ''
    ]);

    return { sucesso: true, urlFoto: arquivo.getUrl() };
  } catch (erro) {
    return { sucesso: false, mensagem: erro.toString() };
  } finally {
    lock.releaseLock();
  }
}

// Rode no editor uma vez para autorizar Drive, Planilha e Maps
function autorizar() {
  DriveApp.getFolderById(PASTA_DRIVE_ID).getName();
  SpreadsheetApp.getActiveSpreadsheet().getName();
  Logger.log(JSON.stringify(getEndereco(-5.3686, -49.1178)));
}

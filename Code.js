/**
 * Web App — Forecast por dia com catálogo de equipamentos
 * - DB mestre com UPSERT (Active/Observacao persistentes)
 * - Catálogo (aba na planilha hospedeira): renome, ativo, equipe, quantidades, observacao
 * - Filtro da UI: equipe = ENGENHARIA CLÍNICA e ativo = true
* - 1 snapshot final por dia (fechamento diário/manual)
 * - Exportação CSV (visão atual e histórico)
 * - Editor do Catálogo dividido em 2 abas (Equipamentos e Manutenção)
 *
 * Pré-requisitos:
 * - Projeto vinculado a uma planilha (container-bound)
 * - Ativar Advanced Drive Service (Drive API) no Apps Script
 * - Ativar Drive API no projeto do Google Cloud
*
 * REVISÃO DE ROBUSTEZ (Princípio 2):
 * - LockService aplicado em todas as funções de leitura/escrita.
 * - try...catch em todos os endpoints para falha elegante no cliente.
 *
 * REVISÃO DE PERFORMANCE (Princípio 1):
 * - Funções de update (archiveDayInDb_, updateCatalog...) convertidas para operações em lote.
 * - Funções de deleção (createOneDaySnapshot_) convertidas para reescrita em lote.
 */

/** Code.gs */

const TIMEZONE = 'America/Sao_Paulo';
const DB_SPREADSHEET_NAME = 'ForecastDB';
const DB_SHEET_NAME = 'DB';
const SNAP_SHEET_NAME = 'SNAPSHOTS';
// nomes das abas
const DB_SHEET   = DB_SHEET_NAME;         // aba onde ficam as linhas "ativas" (banco)
const SNAP_SHEET = SNAP_SHEET_NAME;  // aba de snapshots (histórico)
const DAY_NOTES_SHEET_NAME  = 'DAY_NOTES';
const SNAP_NOTES_SHEET_NAME = 'SNAP_NOTES';
const DURATION_SHEET_NAME = 'DB_DURATIONS';
const TURNAROUND_TIME = 30; // 30 minutos de remanejamento

// Lock timeout (em milissegundos)
const LOCK_TIMEOUT = 15000;

// Filtro de equipe (aplicado nas telas de Visão Atual / Histórico)
const TEAM_FILTER_CANON = 'ENGENHARIA CLINICA'; // normalizado (sem acentos)

// ==================== Entradas públicas ====================

// ==================== Entradas públicas ====================

// ID DA PLANILHA EXTERNA ONDE OS LOGS SERÃO SALVOS
// Cole o ID que você copiou no Passo 1 aqui dentro das aspas
const ID_PLANILHA_LOGS = "1RUnXvdt1SMfJf_uFbVIh2OjkBiPXTkJlAZir7BWGQ0A"; 

// =================================================================
// 1. LEITURA (GET) - Pega Equipamentos da Planilha Atual (Forecast)
// =================================================================
function doGet(e) {
  // Rota JSON para o Launcher
  if (e && e.parameter && e.parameter.mode === 'json') {
    return exportarEquipamentosParaJson(); // Reutiliza a lógica de leitura
  }
  if (e && e.parameter && e.parameter.mode === 'debug') {
    return debugDatabase(e);
  }

  // Rota Padrão (Site do Forecast)
  try {
    var view = e && e.parameter && e.parameter.view;
    var file = (view === 'print') ? 'Impressao' : 'Index';
    return HtmlService
      .createTemplateFromFile(file)
      .evaluate()
      .setTitle('Escalas por Equipamento')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return HtmlService.createHtmlOutput("Erro: " + err.message);
  }
}

function debugDatabase(e) {
  try {
    var props = PropertiesService.getScriptProperties();
    var cache = CacheService.getScriptCache();
    var actions = [];

    if (e && e.parameter) {
      if (e.parameter.setDbId) {
        var oldId = props.getProperty('DB_SPREADSHEET_ID');
        props.setProperty('DB_SPREADSHEET_ID', e.parameter.setDbId);
        actions.push("Updated DB_SPREADSHEET_ID from " + oldId + " to " + e.parameter.setDbId);
      }
      if (e.parameter.clearCache === 'true') {
        cache.remove('ACTIVE_DATES_LIST');
        actions.push("Cleared ACTIVE_DATES_LIST cache");
      }
    }

    var db = getOrCreateDb_();
    
    if (e && e.parameter && e.parameter.setLocale) {
      db.ss.setSpreadsheetLocale(e.parameter.setLocale);
      actions.push("Set spreadsheet locale to " + e.parameter.setLocale);
    }

    var sheet = db.dbSheet;
    var data = sheet.getDataRange().getValues();
    
    var compactRows = data.slice(0, 30).map(function(row) {
      return {
        id: row[0],
        data: row[1],
        dataKey: row[2],
        hora: row[3],
        paciente: row[4],
        cirurgiao: row[6],
        active: row[15]
      };
    });

    // Test access to the other potential database spreadsheet
    var otherDbInfo = null;
    var otherId = '1INcIVY4xYdFCmQbrO4GbudMhLDZ06rQRxSjWb6EN5nk';
    try {
      var otherSs = SpreadsheetApp.openById(otherId);
      var otherSheet = otherSs.getSheetByName(DB_SHEET_NAME);
      var otherRowsCount = otherSheet ? otherSheet.getLastRow() : 0;
      var otherSample = [];
      if (otherSheet && otherRowsCount > 1) {
        var otherData = otherSheet.getRange(1, 1, Math.min(otherRowsCount, 5), otherSheet.getLastColumn()).getValues();
        otherSample = otherData.map(function(row) {
          return {
            id: row[0],
            data: row[1],
            dataKey: row[2],
            hora: row[3],
            paciente: row[4],
            cirurgiao: row[6],
            active: row[15]
          };
        });
      }
      otherDbInfo = {
        accessible: true,
        name: otherSs.getName(),
        locale: otherSs.getSpreadsheetLocale(),
        totalRows: otherRowsCount,
        firstRows: otherSample
      };
    } catch(err) {
      otherDbInfo = {
        accessible: false,
        error: err.message
      };
    }

    var folderInfo = null;
    if (e && e.parameter && e.parameter.listFolder === 'true') {
      try {
        var folder = DriveApp.getFolderById('1kuvIDchNmtd1j8S0ansqqnMKD7KvLFAk');
        var files = folder.getFiles();
        var filesList = [];
        while (files.hasNext()) {
          var f = files.next();
          filesList.push({
            id: f.getId(),
            name: f.getName(),
            mimeType: f.getMimeType(),
            updated: f.getLastUpdated().toISOString()
          });
        }
        folderInfo = {
          name: folder.getName(),
          files: filesList
        };
      } catch(err) {
        folderInfo = {
          error: err.message
        };
      }
    }

    var log = {
      actionsPerformed: actions,
      currentDb: {
        spreadsheetId: db.ss.getId(),
        spreadsheetName: db.ss.getName(),
        spreadsheetUrl: db.ss.getUrl(),
        locale: db.ss.getSpreadsheetLocale(),
        scriptPropertyDbId: props.getProperty('DB_SPREADSHEET_ID'),
        totalRows: data.length,
        firstRows: compactRows,
        activeDates: getActiveDates_(sheet)
      },
      potentialDb1INc: otherDbInfo,
      folderInfo: folderInfo
    };
    return ContentService.createTextOutput(JSON.stringify(log, null, 2))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (e) {
    return ContentService.createTextOutput("Error: " + e.message)
      .setMimeType(ContentService.MimeType.TEXT);
  }
}

// --- FUNÇÃO AUXILIAR QUE LÊ A PLANILHA ---
function getListaEquipamentos() {
  try {
    // Pega a planilha onde o script está vinculado (FORECAST)
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    var sheet = ss.getSheetByName("EQUIPAMENTOS");
    
    if (!sheet) {
      return ContentService.createTextOutput(JSON.stringify(["Erro: Aba EQUIPAMENTOS não encontrada"]))
        .setMimeType(ContentService.MimeType.JSON);
    }

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return ContentService.createTextOutput(JSON.stringify([])).setMimeType(ContentService.MimeType.JSON);

    // Pega Coluna B (Índice 2), da linha 2 até o fim
    // getRange(linha_inicial, coluna_inicial, num_linhas, num_colunas)
    var range = sheet.getRange(2, 2, lastRow - 1, 1); 
    var values = range.getValues();
    
    var lista = [];
    
    // Limpa vazios, duplicatas e espaços
    for (var i = 0; i < values.length; i++) {
      var item = values[i][0];
      if (item && item.toString().trim() !== "") {
        lista.push(item.toString().trim());
      }
    }
    
    // Ordena alfabeticamente para facilitar a busca no Launcher
    lista.sort();

    return ContentService.createTextOutput(JSON.stringify(lista))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (err) {
    return ContentService.createTextOutput(JSON.stringify(["Erro interno: " + err.message]))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

/**
 * OTIMIZAÇÃO (Princípio 3) - ETAPA 1 (RÁPIDA)
 * Busca os dados rápidos do cabeçalho: usuário, notificações e datas.
 */
/**
 * OTIMIZAÇÃO (Princípio 3) - ETAPA 1 (RÁPIDA)
 * Busca os dados rápidos do cabeçalho: usuário e datas.
 * NOTIFICAÇÕES foram movidas para carregamento em segundo plano.
 */
function getHeaderData() {
  var response = {
    user: { email: "Visitante" },
    dates: []
  };

  try {
    // 1. Buscar Usuário (Prioridade Alta)
    try {
      response.user = getUserInfo();
    } catch (e) {
      Logger.log("Erro ao pegar usuário: " + e.message);
      response.user = { email: "Erro ao carregar" };
    }

    // 2. Buscar Datas (Se falhar, retorna array vazio para não travar a UI)
    try {
      var db = getOrCreateDb_();
      response.dates = getActiveDates_(db.dbSheet);
    } catch (e) {
      Logger.log("Erro crítico ao buscar datas no header: " + e.message);
      // Não lança erro, deixa o array vazio para a página carregar
    }

    return response;

  } catch (e) {
    Logger.log("Erro fatal em getHeaderData: " + e.message);
    throw new Error("Falha no sistema: " + e.message);
  }
}

/**
 * CARREGAMENTO EM SEGUNDO PLANO
 * Busca notificações de forma assíncrona, sem bloquear a carga inicial.
 */
function getNotificationsCount() {
  try {
    var notifications = detectCatalogChanges();
    return notifications.length;
  } catch (e) {
    Logger.log("Erro ao pegar notificações em background: " + e.message);
    return 0;
  }
}

/**
 * OTIMIZAÇÃO DE CARGA (Princípio 1 e 3)
 * Busca todos os dados necessários para a carga inicial da página em uma única chamada.
 * Isso reduz 4 chamadas de servidor (usuário, datas, visão, notificações) para 1.
 */
/**
 * OTIMIZAÇÃO (Princípio 3) - ETAPA 2 (LENTA)
 * Busca apenas os dados da tabela (o HTML) para uma data específica.
 * Esta é a chamada lenta que executa a simulação.
 */
function getCurrentViewData(date) {
  try {
    var db = getOrCreateDb_();
    var allDbData = db.dbSheet.getDataRange().getValues(); // Lê a planilha UMA vez
    
    // Se a data for nula (modo 'Todos'), pega a última data
    if (!date) {
      var dates = getActiveDates_(db.dbSheet, allDbData);
      date = dates.length > 0 ? dates[dates.length - 1] : null;
    }
    
    var v = buildHtmlFromDbCurrent_(db.dbSheet, date ? [date] : [], allDbData);
    
    return {
      html: v.html || '<div class="alert alert-secondary">Nenhum dado ativo encontrado. Faça um novo upload.</div>',
      meta: {
        equipamentos: v.equipCount || 0,
        linhasExplodidas: v.rowCount || 0,
        cirurgias: v.surgeryCount || 0, 
        datas: v.datas || []
      }
    };
  } catch (e) {
    Logger.log("Erro grave em getCurrentViewData: " + e.message);
    throw new Error("Falha ao carregar dados da visão: " + e.message);
  }
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Recebe XLS/XLSX (base64), converte (Drive), faz UPSERT no DB.
 * Aplica mapeamento pelo catálogo (renome) e cria entradas novas como INATIVO.
 * Retorna HTML da VISÃO ATUAL somente para as datas importadas (editável) + metas.
 */
/**
 * Ponto de entrada principal para upload de arquivos.
 * Identifica o tipo de arquivo (Forecast ou Duração) pelos cabeçalhos
 * e roteia para a função de processamento correta.
 */
function processUploadedFile(base64, filename, options) {
  try {
    // 1) Converte o arquivo (lógica universal)
    var bytes = Utilities.base64Decode(base64);
    var mime = guessSpreadsheetMime_(filename);
    var blob = Utilities.newBlob(bytes, mime, filename);
    var resource = { name: filename, mimeType: 'application/vnd.google-apps.spreadsheet' };
    var file;
    try { file = Drive.Files.create(resource, blob); }
    catch (err) { throw new Error("Falha ao converter o arquivo para Google Sheets: " + err); }
    var fileId = file && file.id;
    if (!fileId) throw new Error("Não foi possível obter o ID do arquivo convertido.");
    
    // 2) Abre e lê os cabeçalhos para identificar o tipo
    var ss = SpreadsheetApp.openById(fileId);
    ss.setSpreadsheetLocale('pt_BR');
    SpreadsheetApp.flush();
    var sheet = ss.getSheets()[0];
    var headerRange = sheet.getRange(1, 1, 1, sheet.getLastColumn());
    var header = headerRange.getDisplayValues()[0].map(function(h){ return (h || "").toString().trim(); });

    // 3) Roteia para a função correta
    var isForecast = header.indexOf("Data agenda") > -1 && header.indexOf("Equipamento") > -1;
    var isDuration = header.indexOf("Procedimento") > -1 && header.indexOf("Dur") > -1;

    // Limpa o arquivo convertido (agora que já lemos o header)
    var deleteConverted = (options && options.deleteConverted !== false);
    if (deleteConverted) { try { Drive.Files.update({ trashed: true }, fileId); } catch(e) {} }

    if (isForecast) {
      // É um arquivo de Forecast. Passa o ID para o processador de Forecast.
      return processForecastFile_(fileId, filename, options);
    } else if (isDuration) {
      // É um arquivo de Duração. Passa o ID para o processador de Duração.
      return processDurationFile_(fileId, filename, options);
    } else {
      throw new Error("Arquivo não reconhecido. Verifique se as colunas 'Data agenda' e 'Equipamento' (para Forecast) ou 'Procedimento' e 'Dur' (para Duração) existem.");
    }

  } catch (e) {
    Logger.log("Erro em processUploadedFile: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha no processamento: " + e.message);
  }
}

/**
 * Ponto de entrada direto para processamento de dados do front-end (SheetJS).
 * Recebe matrizes de dados processadas no navegador, evitando a conversão lenta via Drive API.
 */
function processUploadedDataDirect(values, rawDates, filename, dateStr) {
  try {
    if (!values || values.length < 2) {
      throw new Error("Planilha vazia ou sem cabeçalho.");
    }
    
    // Identifica o tipo de arquivo pelos cabeçalhos
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    var isForecast = header.indexOf("Data agenda") > -1 && header.indexOf("Equipamento") > -1;
    var isDuration = header.indexOf("Procedimento") > -1 && header.indexOf("Dur") > -1;

    var options = { deleteConverted: false, dateStr: dateStr };

    if (isForecast) {
      return processForecastDataDirect_(values, rawDates, filename, options);
    } else if (isDuration) {
      return processDurationDataDirect_(values, filename, options);
    } else {
      throw new Error("Arquivo não reconhecido. Verifique se as colunas 'Data agenda' e 'Equipamento' (para Forecast) ou 'Procedimento' e 'Dur' (para Duração) existem.");
    }
  } catch (e) {
    Logger.log("Erro em processUploadedDataDirect: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha no processamento: " + e.message);
  }
}

/**
 * Processa o arquivo de DURAÇÃO (ex: duracao8a11nov.xlsx)
 * Faz UPSERT no banco de tempos (DB_DURATIONS).
 */
function processDurationFile_(fileId, filename, options) {
  try {
    var ss = SpreadsheetApp.openById(fileId);
    var sheet = ss.getSheets()[0];
    var values = sheet.getDataRange().getValues(); 
    return processDurationDataDirect_(values, filename, options);
  } catch (e) {
    Logger.log("Erro em processDurationFile_: " + e.message);
    throw new Error(e.message);
  }
}

/**
 * Processa dados de DURAÇÃO diretamente de uma matriz em memória.
 */
function processDurationDataDirect_(values, filename, options) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);

  try {
    if (!values || values.length < 2) throw new Error("Planilha de duração vazia.");

    // 2. Mapear colunas (Procedimento e Dur)
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    var idx = indexColumns_(header, ["Procedimento", "Dur"]);
    
    var incomingMap = {};
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var proc = safeCell_(row[idx["Procedimento"]]);
      var dur = parseInt(row[idx["Dur"]], 10);
      
      if (proc && dur > 0) {
        var key = normalizeForKey_(proc);
        incomingMap[key] = {
          procName: proc,
          duration: dur
        };
      }
    }

    // 3. Fazer UPSERT no DB_DURATIONS
    var dbSheet = getOrCreateDurationDb_();
    var dbData = dbSheet.getDataRange().getValues();
    var colKey = 0; // ProcKey
    var colName = 1; // Procedimento
    var colMin = 2; // DuracaoMin

    var dbMap = {};
    for (var i = 1; i < dbData.length; i++) {
      dbMap[dbData[i][colKey]] = i; // key -> rowIndex
    }

    var updated = 0;
    var toAppend = [];
    
    for (var key in incomingMap) {
      var item = incomingMap[key];
      var rowIndex = dbMap[key];
      
      if (rowIndex) {
        // Atualiza o array em memória
        dbData[rowIndex][colName] = item.procName;
        dbData[rowIndex][colMin] = item.duration;
      } else {
        // Agenda para adicionar
        toAppend.push([key, item.procName, item.duration]);
      }
      updated++;
    }

    // 4. Escrever em lote (Princípio 1)
    if (dbData.length > 1) {
      dbSheet.getRange(1, 1, dbData.length, dbData[0].length).setValues(dbData);
    }
    if (toAppend.length > 0) {
      dbSheet.getRange(dbSheet.getLastRow() + 1, 1, toAppend.length, toAppend[0].length).setValues(toAppend);
    }

    // Limpa o cache
    CacheService.getScriptCache().remove('DURATION_MAP');

    logAuditAction_("UPLOAD_DURATION_XLSX", {
      filename: filename,
      rowsUpdated: updated
    });

    return { updated: updated };

  } catch (e) {
    Logger.log("Erro em processDurationDataDirect_: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha no processamento dos dados de Duração: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Processa o arquivo de FORECAST (lógica antiga do processXLSX).
 * Recebe o ID do arquivo já convertido pelo roteador.
 */
function processForecastFile_(fileId, filename, options) {
  try {
    var ss = SpreadsheetApp.openById(fileId);
    ss.setSpreadsheetLocale('pt_BR');
    SpreadsheetApp.flush();
    var sheet = ss.getSheets()[0];
    var values = sheet.getDataRange().getDisplayValues();
    
    // Procura o cabeçalho e a coluna de data para ler rawDates
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    var idxData = findColIndex_(header, "Data agenda");
    var rawDates = [];
    if (idxData > -1) {
      rawDates = sheet.getRange(1, idxData + 1, sheet.getLastRow(), 1).getValues().map(function(r){ return r[0]; });
    }

    return processForecastDataDirect_(values, rawDates, filename, options);
  } catch (e) {
    Logger.log("Erro em processForecastFile_: " + e.message);
    throw new Error(e.message);
  }
}

/**
 * Processa dados de FORECAST diretamente de matrizes na memória (SheetJS).
 */
function processForecastDataDirect_(values, rawDates, filename, options) {
  try {
    options = options || {};
    var stripQuantities = true;                 

    // 0a) Lê catálogo
    var catalog = getCatalog_({ allowCreate: true });
    // 0b) Lê o banco de tempos (Procedimento -> Duração)
    var durationMap = getDurationMap_();

    if (!values || values.length < 2) {
      throw new Error("Planilha vazia ou sem linhas suficientes.");
    }

    // 2) Mapeia colunas
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    var idx = indexColumns_(header, ["Data agenda","Hora","Cirurgião","Paciente","Procedimento","Sala","Equipamento","Atendimento"]);
    idx["Dt nascimento"] = findColIndex_(header, "Dt nascimento");
    idx["Observação"] = findColIndex_(header, "Observação");

    // Converte datas serializadas do JSON do cliente de volta para objetos Date
    if (rawDates && rawDates.length > 0) {
      rawDates = rawDates.map(function(val) {
        if (typeof val === 'string' && (val.indexOf('-') > -1 || val.indexOf('T') > -1)) {
          var d = new Date(val);
          if (!isNaN(d.getTime())) return d;
        }
        return val;
      });
    }

    // Leitura nativa de datas (evita ambiguidades de formato de string)
    var resolvedDates = [];
    if (idx["Data agenda"] > -1) {
      try {
        if (!rawDates || rawDates.length === 0) {
          rawDates = values.map(function(row){ return row[idx["Data agenda"]]; });
        }
        resolvedDates = resolveDateValues_(rawDates, values, idx["Data agenda"]);
      } catch(e) {
        Logger.log("Erro ao carregar/resolver datas nativas: " + e.message);
      }
    }

    // 3) Monta itens
    var incoming = [];
    var pendingNew = [];
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var dataDisp = resolvedDates[r] || safeCell_(row[idx["Data agenda"]]);
      var horaRaw = safeCell_(row[idx["Hora"]]);
      var cir  = safeCell_(row[idx["Cirurgião"]]);
      var pac = safeCell_(row[idx["Paciente"]]);
      var dtNasc = (idx["Dt nascimento"] > -1) ? safeCell_(row[idx["Dt nascimento"]]) : "";
      var obsRaw = (idx["Observação"] > -1) ? safeCell_(row[idx["Observação"]]) : "";
      var sala = safeCell_(row[idx["Sala"]]); 
      var proc = safeCell_(row[idx["Procedimento"]]);
      var atendimento = safeCell_(row[idx["Atendimento"]]);
      proc = proc.replace(/Lado: Não se aplica/gi, "").replace(/\s+/g, ' ').trim();
      var eqTxt   = safeCell_(row[idx["Equipamento"]]);
      if (!dataDisp && !horaRaw && !cir && !eqTxt) continue;

      var dataKey  = dateKey_(dataDisp);
      var horaDisp = formatTimeDisplay_(horaRaw);

      var procKey = normalizeForKey_(proc);
      var duracaoMin = durationMap[procKey] || 0;

      var itens = splitEquipamentos_(eqTxt, stripQuantities);
      if (!itens.length) itens = [""];

      itens.forEach(function(eqOriginal){
        var eqKey = normalizeForKey_(eqOriginal);
        var rec = catalog.map[eqKey];

        if (!rec) {
          pendingNew.push([eqOriginal, eqOriginal, "ENGENHARIA CLINICA", "ATIVO", 0, 0, ""]);
          rec = { tasy: eqOriginal, desc: eqOriginal, equipe: "ENGENHARIA CLINICA", ativo: true, quantidade: 0, manutencao: 0, observacao: "" };
          catalog.map[eqKey] = rec;
        }
        var displayName = rec.desc || eqOriginal;
        var id = makeId_(dataKey, horaDisp, cir, sala, eqKey);

        incoming.push({
          id: id,
          Data: dataDisp,
          DataKey: dataKey,
          Hora: horaDisp,
          Paciente: pac,
          DtNascimento: dtNasc,
          Cirurgiao: cir,
          Procedimento: proc,
          DuracaoMin: duracaoMin,
          Sala: sala,
          Equipamento: displayName,
          EquipamentoKey: eqKey,
          Atendimento: atendimento,
          Observacao: "",
          ObservacaoPlanilha: obsRaw,
          Active: "TRUE"
        });
      });
    }

    // 4) aplica inclusões no catálogo
    if (pendingNew.length) {
      appendToCatalog_(catalog, pendingNew);
    }

    // 5) Datas do upload
    var uploadDates = {};
    var metaUpdatesByDate = {}; // Agrupador de metadados por data

    incoming.forEach(function(x){ 
      if (x.Data) {
        uploadDates[x.Data] = true;

        var surgeryRawKey = x.DataKey + "|" + x.Hora + "|" + x.Sala + "|" + x.Cirurgiao + "|" + x.Paciente;
        var surgeryDigest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, surgeryRawKey);
        var surgeryId = surgeryDigest.map(function(b){ var h=(b&0xFF).toString(16); return h.length===1?'0'+h:h; }).join('');

        // Detecta Flags usando a nova função com Procedimento e Observação!
        var flags = detectAutoFlagsFromText_(x.Procedimento, x.ObservacaoPlanilha, x.Sala); 
        
        if (flags.isRobotica || flags.isHibrida || flags.isLatex || flags.isLocacao) {
           if (!metaUpdatesByDate[x.Data]) {
             metaUpdatesByDate[x.Data] = {};
           }
           
           var existing = metaUpdatesByDate[x.Data][surgeryId] || {};
           
           metaUpdatesByDate[x.Data][surgeryId] = {
             isRobotica: existing.isRobotica || flags.isRobotica,
             isHibrida:  existing.isHibrida  || flags.isHibrida,
             isLatex:    existing.isLatex    || flags.isLatex,
             isLocacao:  existing.isLocacao  || flags.isLocacao
           };
        }
      }
    });
    
    var uploadDateList = Object.keys(uploadDates).sort(function(a,b){ return dateKey_(a).localeCompare(dateKey_(b)); });

    // 5a) Salva os Metadados Automáticos (Geral)
    for (var dStr in metaUpdatesByDate) {
      if (metaUpdatesByDate.hasOwnProperty(dStr)) {
        updateSurgeryMetaBatch_(dStr, metaUpdatesByDate[dStr], 'geral'); 
      }
    }

    // 5b) Calcula contagem de cirurgias por data
    var surgeryCountByDate = {};
    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var dataRaw = safeCell_(row[idx["Data agenda"]]);
      var horaRaw = safeCell_(row[idx["Hora"]]);
      var cir = safeCell_(row[idx["Cirurgião"]]);
      var sala = safeCell_(row[idx["Sala"]]);
      
      if (!dataRaw) continue;
      
      var dataDisp = resolvedDates[r] || formatDateDisplay_(dataRaw);
      var horaDisp = formatTimeDisplay_(horaRaw);
      
      if (!surgeryCountByDate[dataDisp]) {
        surgeryCountByDate[dataDisp] = {};
      }
      
      var surgeryKey = dataDisp + "|" + horaDisp + "|" + cir + "|" + sala;
      surgeryCountByDate[dataDisp][surgeryKey] = true;
    }

    var cache = CacheService.getScriptCache();
    for (var dateKey in surgeryCountByDate) {
      var count = Object.keys(surgeryCountByDate[dateKey]).length;
      cache.put('SURGERY_COUNT_' + dateKey_(dateKey), String(count), 21600);
    }

    // 6) UPSERT no DB
    var db = getOrCreateDb_();
    var upsertResult = upsertIntoDb_(db.dbSheet, incoming, uploadDateList);

    // 7) Render HTML (somente da última data)
    var lastImportedDate = uploadDateList.length > 0 ? uploadDateList[uploadDateList.length - 1] : null;
    var htmlCurrent = buildHtmlFromDbCurrent_(db.dbSheet, lastImportedDate ? [lastImportedDate] : []);

    logAuditAction_("UPLOAD_FORECAST_XLSX", {
      filename: filename,
      datesImported: uploadDateList,
      rowsInserted: upsertResult.inserted,
      rowsUpdated: upsertResult.updated,
      rowsDeactivated: upsertResult.deactivated
    });

    CacheService.getScriptCache().remove('ACTIVE_DATES_LIST');

    return {
      html: htmlCurrent.html,
      meta: {
        equipamentos: htmlCurrent.equipCount,
        linhasExplodidas: htmlCurrent.rowCount,
        datas: htmlCurrent.datas,
        upsert: upsertResult
      }
    };
  } catch (e) {
    Logger.log("Erro em processForecastDataDirect_: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha no processamento do arquivo de Forecast: " + e.message);
  }
}

/**
 * Retorna o conteúdo HTML de um arquivo de página/componente.
 * @param {string} pageName O nome do arquivo HTML sem a extensão.
 * @returns {string} O conteúdo HTML do arquivo.
*/
function getPageHtml(pageName) {
  try {
    // Mapeamento de segurança: Nome da Rota -> Arquivo físico .html
    const allowedPages = {
      // Novas Rotas
      'Uploads': 'Page-Uploads',
      'Suprimentos': 'Page-Patients', // Reusa o layout base, o JS vai adaptar
      'CME': 'Page-Patients',
      'CentroCirurgico': 'Page-Patients',
      'Agendamento': 'Page-Patients',
      'EngClinica': 'Page-Patients', // Redireciona para o atual
      // Rotas Antigas/Existentes
      'EngClinicaEquip': 'Page-Current', // ROTA TEMPORÁRIA (Antiga Eng)
      'Current': 'Page-Current',
      'History': 'Page-History',
      'Patients': 'Page-Patients',
      'Pendencias': 'Page-Pendencias',
      'Equip': 'Page-Equip',
      'Maint': 'Page-Maint',
      'Usage': 'Page-Usage',
      'Gantt': 'Page-Gantt',
      'Analytics': 'Page-Analytics',
      'Profile': 'Page-Profile',
      'Dashboard': 'Page-Dashboard',
      'Audit': 'Page-Audit'
    };
    
    const fileName = allowedPages[pageName];
    
    if (fileName) {
      return HtmlService.createHtmlOutputFromFile(fileName).getContent();
    } else {
      return '<div class="alert alert-danger">Página não encontrada ou acesso negado: ' + pageName + '</div>';
    }
  } catch (e) {
    Logger.log("Erro em getPageHtml: " + e.message);
    throw new Error("Falha ao carregar página: " + e.message);
  }
}

/** Salva observações no DB (visão atual) */
function updateObservations(updates) {
  if (!updates || !updates.length) return { updated: 0 };
  
  // Princípio 2: Robustez (LockService)
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);

  try {
    var db = getOrCreateDb_();
    var sheet = db.dbSheet;

    // Princípio 1: Leitura em massa
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return { updated: 0 };

    var header = data[0];
    var colIndex = {
      ID: header.indexOf("ID"),
      Observacao: header.indexOf("Observacao")
    };
    if (colIndex.ID < 0 || colIndex.Observacao < 0) throw new Error("Colunas ID/Observacao não encontradas no DB.");

    // Mapeia IDs para o índice da linha no array (0-based)
    var rowIndexById = {};
    for (var r = 1; r < data.length; r++) {
      var id = data[r][colIndex.ID];
      if (id) rowIndexById[id] = r;
    }

    var updated = 0;
    var changesMade = false;
    
    // Princípio 1: Operação em memória
    updates.forEach(function(u) {
      var r = rowIndexById[u.id];
      if (r != null) { // A linha com o ID foi encontrada no array
        // Modifica o array 'data' em memória, não a planilha diretamente
        if (data[r][colIndex.Observacao] !== String(u.obs || "").trim()) {
          data[r][colIndex.Observacao] = String(u.obs || "").trim();
          changesMade = true;
        }
        updated++;
      }
    });

    // Princípio 1: Escrita em massa (se necessário)
    if (changesMade) {
      sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
    }

    logAuditAction_("SAVE_OBSERVATIONS", {
      totalUpdated: updated, 
      recordCount: updates.length
    });


    return { updated: updated };

  } catch (e) {
    Logger.log("Erro em updateObservations: " + e.message);
    throw new Error("Falha ao salvar observações: " + e.message);
  } finally {
    // Princípio 2: Libera o lock
    lock.releaseLock();
  }
}

/** Carrega visão a partir do DB.
 * params = { mode: 'current' | 'snapshot', date?: 'dd/MM/yyyy' }
 */
function getViewFromDb(params) {
  try {
    params = params || {};
    var mode = params.mode || 'current';
    var date = params.date || null;

    var db = getOrCreateDb_();

    if (mode === 'current') {
      var dates = date ? [date] : getActiveDates_(db.dbSheet);
      var v = buildHtmlFromDbCurrent_(db.dbSheet, dates);
      // fallback defensivo
      v = v || { html: '', datas: [], equipCount: 0, rowCount: 0, surgeryCount: 0 };
      return {
        html: v.html || '',
        meta: { 
          datas: v.datas || [], 
          equipamentos: v.equipCount || 0, 
          linhasExplodidas: v.rowCount || 0,
          cirurgias: v.surgeryCount || 0  // ⬅️ ADICIONAR ESTA LINHA
        }
      };
    }

    if (mode === 'snapshot') {
      if (!date) throw new Error("Informe a data (dd/MM/yyyy) para visualizar o histórico.");
      var s = buildHtmlFromSnapshots_(db.snapSheet, date);
      s = s || { html: '', datas: [date], equipCount: 0, rowCount: 0 };
      return {
        html: s.html || '',
        meta: { datas: s.datas || [date], equipamentos: s.equipCount || 0, linhas: s.rowCount || 0 }
      };
    }

    throw new Error("Modo inválido. Use 'current' ou 'snapshot'.");
  } catch (e) {
    Logger.log("Erro em getViewFromDb: " + e.message);
    throw new Error("Falha ao carregar visão: " + e.message);
  }
}

/** Datas disponíveis (chips) */
function getAvailableDates(mode) {
  try {
    var db = getOrCreateDb_();
    mode = mode || 'current';
    if (mode === 'current') return getActiveDates_(db.dbSheet);
    if (mode === 'snapshot') return getSnapshotDates_(db.snapSheet);
    return [];
  } catch (e) {
    Logger.log("Erro em getAvailableDates: " + e.message);
    // falha silenciosa, retorna array vazio
    return [];
  }
}

/** Exporta CSV do dia (visão atual ou snapshot). */
function exportCsv(params) {
  try {
    params = params || {};
    var mode = params.mode || 'current';
    var date = params.date;
    if (!date) throw new Error("Informe a data para exportar CSV (dd/MM/yyyy).");

    var rows;
    if (mode === 'current') {
      rows = getRowsFromDbCurrent_(getOrCreateDb_().dbSheet, [date]);
    } else if (mode === 'snapshot') {
      rows = getRowsFromSnapshot_(getOrCreateDb_().snapSheet, date);
    } else {
      throw new Error("Modo inválido. Use 'current' ou 'snapshot'.");
    }

    var headers = ["Data","Hora","Cirurgião","Procedimento","Duração (min)","Sala","Equipamento","Observação"];
    var csv = [headers.join(";")].concat(rows.map(function(r){
      return [r.data, r.hora, r.cir, r.proc, r.dur, r.sala, r.eq, r.obs].map(csvEscape_).join(";");
    })).join("\n");

    var bytes = Utilities.newBlob(csv, 'text/csv', 'export.csv').getBytes();
    return {
      filename: 'forecast_' + dateKey_(date) + '_' + mode + '.csv',
      mimeType: 'text/csv',
      base64: Utilities.base64Encode(bytes)
    };
  } catch (e) {
    Logger.log("Erro em exportCsv: " + e.message);
    throw new Error("Falha ao exportar CSV: " + e.message);
  }
}

// ==================== Fechamento diário / snapshots ====================

/** Gatilho de tempo: roda 00:05 e fecha o dia anterior */
function dailyClose() {
  var today = nowInTz_();
  var yest = new Date(today.getTime() - 24*60*60*1000);
  var ddmmyyyy = Utilities.formatDate(yest, TIMEZONE, 'dd/MM/yyyy');
  
  // Como é um gatilho, precisa de seu próprio try/catch
  try {
    finalizeDate(ddmmyyyy);
  } catch (e) {
    Logger.log("Falha no dailyClose para " + ddmmyyyy + ": " + e.message);
  }
}

/**
 * Fechamento manual de uma data específica.
 * ACEITA overrides de notas para garantir que saiam no PDF.
 */
/**
 * Fechamento manual de uma data específica.
 * [CORRIGIDO] Persiste observações e notas antes de gerar snapshot/PDF.
 */
/**
 * Fechamento manual de uma data específica.
 * [CORRIGIDO V2] Garante envio das Notas Gerais e do Dia para o PDF via memória, 
 * evitando atrasos de leitura do banco de dados (Spreadsheet Flush).
 */
/**
 * Fechamento manual de uma data específica.
 * [CORRIGIDO FINAL] Passa os textos diretamente para o Snapshot, sem depender de leitura do banco.
 */
function finalizeDate(ddmmyyyy, overrides) {
  var lock = LockService.getScriptLock();
  // Aumentei o tempo de espera para garantir que não haja conflito
  lock.waitLock(30000); 
  
  try {
    var db = getOrCreateDb_();
    overrides = overrides || {}; 

    // 1. Definição ABSOLUTA dos textos (Prioridade: O que veio da tela)
    // Se não veio nada da tela (undefined), tenta ler do banco. Se veio string vazia, usa vazia.
    var finalDayNote = "";
    if (overrides.dayNote !== undefined) {
      finalDayNote = overrides.dayNote;
    } else {
      var existing = getDayNote({ date: ddmmyyyy });
      finalDayNote = existing.note || "";
    }

    var finalGeneralNote = "";
    if (overrides.generalNote !== undefined) {
      finalGeneralNote = overrides.generalNote;
    } else {
      var genObj = getGeneralNote();
      finalGeneralNote = genObj.note || "";
    }

    // 2. Persistência IMEDIATA (Salva antes de qualquer outra coisa)
    
    // 2a. Salva Observações das Linhas (se houver)
    if (overrides.rowObs) {
       var updates = [];
       for (var id in overrides.rowObs) {
         if (overrides.rowObs.hasOwnProperty(id)) {
           updates.push({ id: id, obs: overrides.rowObs[id] });
         }
       }
       if (updates.length > 0) updateObservations(updates);
    }

    // 2b. Salva Notas (Crucial para persistência e Snapshot)
    // Força a gravação da Nota Geral nas Propriedades do Script
    saveGeneralNote(finalGeneralNote); 
    // Força a gravação da Nota do Dia na planilha DAY_NOTES
    upsertDayNote({ date: ddmmyyyy, note: finalDayNote });

    // Força o Google Sheets a processar todas as pendências agora
    SpreadsheetApp.flush(); 

    // 3. Criação dos Snapshots
    
    // 3a. Snapshot dos dados (linhas)
    createOneDaySnapshot_(db.snapSheet, db.dbSheet, ddmmyyyy);
    
    // 3b. Snapshot das NOTAS (SNAP_NOTES)
    // AQUI ESTAVA O ERRO: Passamos as variáveis 'final...' que acabamos de definir
    var ns = getNotesSheets_();
    snapshotDayNote_(ns.snapNotes, ns.dayNotes, ddmmyyyy, finalGeneralNote, finalDayNote);

    // 4. Geração do PDF
    // Passamos o objeto overrides preenchido com as variáveis finais garantidas
    var pdfOverrides = {
      dayNote: finalDayNote,
      generalNote: finalGeneralNote,
      rowObs: overrides.rowObs
    };
    sendForecastPdf_(ddmmyyyy, pdfOverrides);

    // 5. Arquivamento (Remove da visão atual)
    archiveDayInDb_(db.dbSheet, ddmmyyyy);

    logAuditAction_("CLOSE_DAY", { date: ddmmyyyy, snapshotCreated: true });

    return { ok: true, date: ddmmyyyy };

  } catch (e) {
    Logger.log("Erro FATAL em finalizeDate: " + e.message);
    throw new Error("Falha ao finalizar o dia: " + e.message);
  } finally {
    lock.releaseLock();
  }
}
// ==================== Núcleo de DB / UPSERT ====================

function getOrCreateDb_() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty('DB_SPREADSHEET_ID');
  var ss;
  if (id) {
    try { ss = SpreadsheetApp.openById(id); }
    catch(e) { id = null; }
  }
  if (!id) {
    ss = SpreadsheetApp.create(DB_SPREADSHEET_NAME);
    props.setProperty('DB_SPREADSHEET_ID', ss.getId());
  }
  
  var dbSheet = ss.getSheetByName(DB_SHEET_NAME);
  if (!dbSheet) dbSheet = ss.insertSheet(DB_SHEET_NAME);
  ensureDbHeader_(dbSheet);

  var snapSheet = ss.getSheetByName(SNAP_SHEET_NAME);
  if (!snapSheet) snapSheet = ss.insertSheet(SNAP_SHEET_NAME);
  ensureSnapHeader_(snapSheet);

  // --- NOVO: Garante a aba de Metadados ---
  var metaSheet = ss.getSheetByName('PATIENTS_META');
  if (!metaSheet) {
    metaSheet = ss.insertSheet('PATIENTS_META');
    // Cabeçalho para armazenar o JSON flexível
    metaSheet.appendRow(["Date", "DateKey", "SurgeryId", "DataJSON", "UpdatedAt", "UpdatedBy", "CreatedAt"]);
    metaSheet.setFrozenRows(1);
  }
  // ----------------------------------------

  return { ss: ss, dbSheet: dbSheet, snapSheet: snapSheet };
}

function ensureDbHeader_(sheet) {
  var expectedHeader = ["ID","Data","DataKey","Hora","Paciente","DtNascimento","Cirurgiao","Procedimento","Sala","Equipamento","EquipamentoKey","DuracaoMin","Atendimento","Observacao","ObservacaoPlanilha","Active","LastImportAt"];
  
  var currentHeader = [];
  if (sheet.getLastRow() >= 1) {
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  }

  // Se estiver vazio, cria tudo
  if (currentHeader.length === 0) {
    sheet.getRange(1,1,1,expectedHeader.length).setValues([expectedHeader]);
    sheet.setFrozenRows(1);
    var dataKeyCol = expectedHeader.indexOf("DataKey") + 1;
    sheet.getRange(2, dataKeyCol, Math.max(1, sheet.getMaxRows()-1)).setNumberFormat("@");
    return;
  }

  // Verifica se faltam colunas essenciais e as adiciona
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    
    // Lista de colunas críticas para verificar/criar
    var checks = ["Procedimento", "DuracaoMin", "Paciente", "DtNascimento", "ObservacaoPlanilha"];
    
    checks.forEach(function(colName) {
      var idx = currentHeader.indexOf(colName);
      if (idx === -1) {
        // Adiciona no final se não existir
        var lastCol = sheet.getLastColumn();
        sheet.getRange(1, lastCol + 1).setValue(colName);
        // Atualiza o header atual para a próxima iteração
        currentHeader.push(colName);
      }
    });
    
  } finally {
    lock.releaseLock();
  }
  
  // Formatação DataKey
  var keyIdx = currentHeader.indexOf("DataKey");
  if (keyIdx > -1) {
     sheet.getRange(2, keyIdx + 1, Math.max(1, sheet.getMaxRows()-1)).setNumberFormat("@");
  }
}

function ensureSnapHeader_(sheet) {
  var expectedHeader = ["Data","SnapshotAt","Hora","Cirurgiao","Procedimento","DuracaoMin","Sala","Equipamento","Atendimento","Observacao"];
  var currentHeader = [];
  if (sheet.getLastRow() >= 1) {
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  }

  var procIndex = currentHeader.indexOf("Procedimento");
  var expectedIndex = expectedHeader.indexOf("Procedimento"); // 4

  // Se o header estiver vazio ou a coluna já existir na posição certa, força a reescrita (se vazio) ou sai (se certo)
  if (currentHeader.length === 0 || (procIndex === expectedIndex && currentHeader.length === expectedHeader.length)) {
    var same = expectedHeader.every(function(h, i){ return currentHeader[i] === h; });
  if (same) return;

    if (currentHeader.length === 0) {
      sheet.getRange(1,1,1,expectedHeader.length).setValues([expectedHeader]);
      sheet.setFrozenRows(1);
      return;
    }
  }
  
  // Lock necessário para migrar o schema
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    // Re-valida header caso outro processo tenha corrigido
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    // Verifica 'Procedimento'
    var procIndex = currentHeader.indexOf("Procedimento");
    if (procIndex === -1) {
      var expectedProcIndex = expectedHeader.indexOf("Procedimento");
      sheet.insertColumnAfter(expectedProcIndex);
      sheet.getRange(1, expectedProcIndex + 1).setValue("Procedimento");
    }
    
    // Verifica 'DuracaoMin'
    var durIndex = currentHeader.indexOf("DuracaoMin");
    if (durIndex === -1) {
      var expectedDurIndex = expectedHeader.indexOf("DuracaoMin");
      sheet.insertColumnAfter(expectedDurIndex);
      sheet.getRange(1, expectedDurIndex + 1).setValue("DuracaoMin");
    }
  } finally {
    lock.releaseLock();
  }
}

function upsertIntoDb_(sheet, incoming, uploadDateList) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);

  try {
    var now = nowInTz_();
    var nowStr = Utilities.formatDate(now, TIMEZONE, "yyyy-MM-dd HH:mm:ss");

    var dataAll = sheet.getDataRange().getValues();
    var header = dataAll[0];
    var col = {
      ID: header.indexOf("ID"),
      Data: header.indexOf("Data"),
      DataKey: header.indexOf("DataKey"),
      Hora: header.indexOf("Hora"),
      Cirurgiao: header.indexOf("Cirurgiao"),
      Paciente: header.indexOf("Paciente"),
      DtNascimento: header.indexOf("DtNascimento"), // Novo
      Procedimento: header.indexOf("Procedimento"),
      Sala: header.indexOf("Sala"),
      Equipamento: header.indexOf("Equipamento"),
      EquipamentoKey: header.indexOf("EquipamentoKey"),
      DuracaoMin: header.indexOf("DuracaoMin"),
      Atendimento: header.indexOf("Atendimento"),
      Observacao: header.indexOf("Observacao"),
      ObservacaoPlanilha: header.indexOf("ObservacaoPlanilha"), // <--- ESSA LINHA FALTAVA
      Active: header.indexOf("Active"),
      LastImportAt: header.indexOf("LastImportAt")
    };

    var rowIndexById = {};
    for (var r = 1; r < dataAll.length; r++) {
      var id = dataAll[r][col.ID];
      if (id) rowIndexById[id] = r;
    }

    var updates = 0, inserts = 0;
    var appendRows = [];
    var changesMade = false;

    // Princípio 1: Operação em memória
    incoming.forEach(function(x) {
      var r = rowIndexById[x.id];
      if (r != null) {
        // Atualiza o array 'dataAll' em memória
        dataAll[r][col.Data] = x.Data;
        dataAll[r][col.DataKey] = x.DataKey;
        dataAll[r][col.Hora] = x.Hora;
        dataAll[r][col.Cirurgiao] = x.Cirurgiao;
        dataAll[r][col.Paciente] = x.Paciente;
        dataAll[r][col.DtNascimento] = x.DtNascimento;
        dataAll[r][col.Procedimento] = x.Procedimento;
        dataAll[r][col.Sala] = x.Sala;
        dataAll[r][col.Equipamento] = x.Equipamento;
        dataAll[r][col.EquipamentoKey] = x.EquipamentoKey;
        dataAll[r][col.DuracaoMin] = x.DuracaoMin;
        dataAll[r][col.Atendimento] = x.Atendimento;
        // Salva a observação original da planilha (Coluna Oculta/Sistema)
        dataAll[r][col.ObservacaoPlanilha] = x.ObservacaoPlanilha || ""; 

        // Atualiza observação editável se vier preenchida no Excel
        if (x.Observacao !== "") {
             dataAll[r][col.Observacao] = x.Observacao; 
        }
        dataAll[r][col.Active] = "TRUE";
        dataAll[r][col.LastImportAt] = nowStr;
        changesMade = true;
   
        updates++;
      } else {
        // Cria uma linha vazia com o tamanho exato do cabeçalho
        var newRow = new Array(header.length).fill("");
        // Preenche cada campo no índice correto, independente da ordem das colunas
        newRow[col.ID] = x.id;
        newRow[col.Data] = x.Data;
        newRow[col.DataKey] = x.DataKey;
        newRow[col.Hora] = x.Hora;
        newRow[col.Cirurgiao] = x.Cirurgiao;
        newRow[col.Paciente] = x.Paciente;
        newRow[col.DtNascimento] = x.DtNascimento;
        newRow[col.Procedimento] = x.Procedimento;
        newRow[col.Sala] = x.Sala;
        newRow[col.Equipamento] = x.Equipamento;
        newRow[col.EquipamentoKey] = x.EquipamentoKey;
        newRow[col.DuracaoMin] = x.DuracaoMin;
        newRow[col.Atendimento] = x.Atendimento;
        newRow[col.ObservacaoPlanilha] = x.ObservacaoPlanilha || ""; // <--- LINHA ADICIONADA
        newRow[col.Observacao] = x.Observacao || ""; // Salva a observação vinda do Excel
        newRow[col.Active] = "TRUE";
        newRow[col.LastImportAt] = nowStr;

        appendRows.push(newRow);
        inserts++;
      }
    });

    // Desativar ausentes das datas importadas (também em memória)
    var incomingByDate = {};
    uploadDateList.forEach(function(d){ incomingByDate[dateKey_(d)] = {}; });
    incoming.forEach(function(x){ incomingByDate[x.DataKey][x.id] = true; });

    var deactivated = 0;
    for (var i = 1; i < dataAll.length; i++) {
      var dKey = toKeyString_(dataAll[i][col.DataKey]);
      if (incomingByDate[dKey]) {
        var id = dataAll[i][col.ID];
        var isIncoming = !!incomingByDate[dKey][id];
        if (!isIncoming && !isFalse_(dataAll[i][col.Active])) {
          dataAll[i][col.Active] = "FALSE";
          changesMade = true;
          deactivated++;
        }
      }
    }

    // Princípio 1: Grava as atualizações e desativações de uma só vez
    if (changesMade) {
      sheet.getRange(1, 1, dataAll.length, header.length).setValues(dataAll);
    }

    // Adiciona as novas linhas (já era otimizado)
    if (appendRows.length) {
      sheet.getRange(sheet.getLastRow() + 1, 1, appendRows.length, appendRows[0].length).setValues(appendRows);
    }

    return { inserted: inserts, updated: updates, deactivated: deactivated };
  
  } catch (e) {
    Logger.log("Erro em upsertIntoDb_: " + e.message);
    throw new Error("Falha ao salvar dados no DB: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

// ==================== Catálogo (planilha hospedeira) ====================

// ==================== Catálogo (planilha hospedeira) ====================

function getCatalog_(opts) {
  opts = opts || {};
  var allowCreate = (opts.allowCreate !== false);
  
  // Tenta ler do cache primeiro
  var cache = CacheService.getScriptCache();
  var CACHE_KEY = 'CATALOG_MAP_V2'; // Mudei a chave para forçar refresh

  if (!allowCreate) {
    var cached = cache.get(CACHE_KEY);
    if (cached) {
      try {
        var catalogData = JSON.parse(cached);
        return { sheet: null, idx: null, map: catalogData.map };
      } catch (e) {}
    }
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error("Projeto não está vinculado a uma planilha.");

  // 1. Tenta encontrar a aba pelo nome exato (Mais seguro)
  var target = ss.getSheetByName('EQUIPAMENTOS');
  var idx = null;

  // 2. Se não achou pelo nome, tenta varrer procurando colunas essenciais
  if (!target) {
    // Requisitos MÍNIMOS para identificar a aba (sem 'cor' para evitar erro)
    var req = ["descricao_tasy", "descricao", "equipe", "ativo"];
    
    ss.getSheets().forEach(function(sh){
      if (target) return;
      var h = sh.getRange(1,1,1,Math.max(1, sh.getLastColumn())).getValues()[0].map(function(c){ return normalize_(c); });
      var ok = req.every(function(label){ return h.indexOf(label) >= 0; });
      if (ok) target = sh;
    });
  }

  // 3. Se ainda não existe e pode criar
  if (!target && allowCreate) {
    var lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT);
    try {
      // Re-verifica
      target = ss.getSheetByName('EQUIPAMENTOS');
      if (!target) {
        target = ss.insertSheet('EQUIPAMENTOS');
        ensureCatalogHeader_(target);
      }
    } finally {
      lock.releaseLock();
    }
  } else if (!target && !allowCreate) {
    return { sheet: null, idx: null, map: {} };
  }

  // 4. Garante que a coluna 'cor' exista na aba encontrada
  if (target) {
    var headerRange = target.getRange(1, 1, 1, Math.max(1, target.getLastColumn()));
    var currentHeader = headerRange.getValues()[0].map(function(c){ return normalize_(c); });
    
    // Se não tem a coluna 'cor', cria ela agora
    if (currentHeader.indexOf('cor') === -1) {
       var newCol = currentHeader.length + 1;
       target.getRange(1, newCol).setValue('Cor');
       // Atualiza o header local
       currentHeader.push('cor');
    }

    // Mapeia os índices dinamicamente
    idx = {};
    var mapCols = ["descricao_tasy","descricao","equipe","ativo","quantidade","manutencao","observacao","cor"];
    mapCols.forEach(function(label){ idx[label] = currentHeader.indexOf(label); });
  }

  // 5. Lê os dados
  var data = target.getDataRange().getValues();
  var map = {};
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var tasy = String(row[idx.descricao_tasy] || "").trim();
    var desc = String(row[idx.descricao] || tasy).trim();
    var equipe = String(row[idx.equipe] || "").trim();
    var ativo = parseAtivo_(row[idx.ativo]);
    var qtd = parseInt(row[idx.quantidade], 10); if (isNaN(qtd)) qtd = 0;
    var manut = parseInt(row[idx.manutencao], 10); if (isNaN(manut)) manut = 0;
    var obs = String(row[idx.observacao] || "").trim();
    // Leitura segura da cor (se a coluna não existia antes, idx.cor pode ser -1 ou undefined na primeira passada, trata isso)
    var cor = (idx.cor > -1) ? String(row[idx.cor] || "#999999").trim() : "#999999";
    if (!cor) cor = "#999999";

    var rec = { tasy: tasy, desc: desc, equipe: equipe, ativo: ativo, quantidade: qtd, manutencao: manut, observacao: obs, cor: cor };

    var k1 = normalizeForKey_(tasy);
    var k2 = normalizeForKey_(desc);
    if (k1) map[k1] = rec;
    if (k2) map[k2] = rec;
  }

  if (map && Object.keys(map).length > 0) {
    cache.put(CACHE_KEY, JSON.stringify({ map: map}), 600);
  }
  
  return { sheet: target, idx: idx, map: map };
}

function ensureCatalogHeader_(sheet) {
  var header = ["descricao_tasy","descricao","equipe","ativo","quantidade","manutencao","observacao","cor"];
  
  if (sheet.getLastRow() === 0) {
      sheet.getRange(1,1,1,header.length).setValues([header]);
      sheet.setFrozenRows(1);
  } else {
      // Se já existe dados, apenas verifica se falta alguma coluna no final
      var current = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(function(c){ return normalize_(c); });
      if (current.indexOf('cor') === -1) {
          sheet.getRange(1, current.length + 1).setValue('Cor');
      }
  }
}

function appendToCatalog_(catalog, rows) {
  if (!catalog || !catalog.sheet || !rows || !rows.length) return;

  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    if (!catalog.idx) ensureCatalogHeader_(catalog.sheet);
    var start = catalog.sheet.getLastRow() + 1;
    catalog.sheet.getRange(start, 1, rows.length, 7).setValues(rows);
  } finally {
    lock.releaseLock();
  }
}

// ---------- Endpoints para UI do Catálogo (dividido em 2 abas) ----------

/** Retorna todas as linhas do catálogo + URL da planilha hospedeira */
function getCatalogForUi() {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove('CATALOG_MAP');
    var cat = getCatalog_({ allowCreate: true });
    var ss = SpreadsheetApp.getActiveSpreadsheet();

    var data = cat.sheet.getDataRange().getValues();
    var rows = [];
    for (var i = 1; i < data.length; i++) {
      var r = data[i];
      rows.push({
        row: i + 1, // índice 1-based
        descricao_tasy: r[cat.idx.descricao_tasy] || "",
        descricao:      r[cat.idx.descricao]      || "",
        equipe:         r[cat.idx.equipe]         || "",
        ativo:          r[cat.idx.ativo]          || "",
        quantidade:     r[cat.idx.quantidade]     || 0,
        manutencao:     r[cat.idx.manutencao]     || 0,
        observacao:     r[cat.idx.observacao]     || ""
      });
    }
    return { rows: rows, url: ss.getUrl() };
  } catch (e) {
    Logger.log("Erro em getCatalogForUi: " + e.message);
    throw new Error("Falha ao carregar catálogo: " + e.message);
  }
}

/** Atualiza SOMENTE nomes e status (aba Equipamentos) */
function updateCatalogNamesStatus(rows) {
  if (!rows || !rows.length) return { updated: 0 };
  
  // Princípio 2: Lock
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);

  try {
    var cat = getCatalog_({ allowCreate: true });
    if (!cat.sheet) throw new Error("Planilha do catálogo não encontrada.");
    
    // Princípio 1: Leitura em massa
    var data = cat.sheet.getDataRange().getValues();
    var updated = 0;
    var changesMade = false;

    // Mapeia as linhas recebidas (índice 1-based) para o array (0-based)
    var updatesByRowIndex = {};
    rows.forEach(function(r) {
      var rowIndex = parseInt(r.row, 10) - 1; // Converte 1-based para 0-based
      if (rowIndex > 0 && rowIndex < data.length) { // Garante que é válido
        updatesByRowIndex[rowIndex] = r;
      }
    });

    // Princípio 1: Operação em memória
    for (var r_idx in updatesByRowIndex) {
      if (updatesByRowIndex.hasOwnProperty(r_idx)) {
        var r = Number(r_idx);
        var update = updatesByRowIndex[r];
        
        if ('descricao_tasy' in update && data[r][cat.idx.descricao_tasy] !== update.descricao_tasy) {
          data[r][cat.idx.descricao_tasy] = update.descricao_tasy || "";
          changesMade = true;
        }
        if ('descricao' in update && data[r][cat.idx.descricao] !== update.descricao) {
          data[r][cat.idx.descricao] = update.descricao || "";
          changesMade = true;
        }
        if ('ativo' in update) {
          var newVal = (String(update.ativo || "").trim() || "INATIVO");
          if (data[r][cat.idx.ativo] !== newVal) {
            data[r][cat.idx.ativo] = newVal;
            changesMade = true;
          }
        }
        updated++;
      }
    }

    // Princípio 1: Escrita em massa
    if (changesMade) {
      cat.sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
    }

    logAuditAction_("UPDATE_CATALOG_NAMES", {
      updated: updated,
      team: rows.length > 0 ? rows[0].equipe : "N/A"
    });

    return { updated: updated };

  } catch (e) {
    Logger.log("Erro em updateCatalogNamesStatus: " + e.message);
    throw new Error("Falha ao atualizar catálogo: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Atualiza SOMENTE inventário (aba Manutenção) E A COR */
function updateCatalogInventory(rows) {
  if (!rows || !rows.length) return { updated: 0 };

  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);

  try {
    // Busca o catálogo (agora já com a coluna Cor criada automaticamente)
    var cat = getCatalog_({ allowCreate: true });
    if (!cat.sheet) throw new Error("Planilha do catálogo não encontrada.");

    var data = cat.sheet.getDataRange().getValues();
    var updated = 0;
    var changesMade = false;

    // Mapeia linhas
    var updatesByRowIndex = {};
    rows.forEach(function(r) {
      var rowIndex = parseInt(r.row, 10) - 1; 
      if (rowIndex > 0 && rowIndex < data.length) {
        updatesByRowIndex[rowIndex] = r;
      }
    });

    // Aplica alterações
    for (var r_idx in updatesByRowIndex) {
      if (updatesByRowIndex.hasOwnProperty(r_idx)) {
        var r = Number(r_idx);
        var update = updatesByRowIndex[r];

        var qtd = Number(update.quantidade || 0);
        var man = Number(update.manutencao || 0);
        var obs = String(update.observacao || "");
        var desc = String(update.descricao || ""); 
        var cor = String(update.cor || ""); // <--- LÊ A COR QUE VEIO DO SITE

        if ('descricao' in update && data[r][cat.idx.descricao] !== desc) {
          data[r][cat.idx.descricao] = desc;
          changesMade = true;
        }
        if ('quantidade' in update && Number(data[r][cat.idx.quantidade]) !== qtd) {
          data[r][cat.idx.quantidade] = qtd;
          changesMade = true;
        }
        if ('manutencao' in update && Number(data[r][cat.idx.manutencao]) !== man) {
          data[r][cat.idx.manutencao] = man;
          changesMade = true;
        }
        if ('observacao' in update && data[r][cat.idx.observacao] !== obs) {
          data[r][cat.idx.observacao] = obs;
          changesMade = true;
        }
        
        // --- TRECHO NOVO: SALVA A COR ---
        // Verifica se a coluna 'cor' existe no índice e salva
        if ('cor' in update && cat.idx.cor !== undefined && data[r][cat.idx.cor] !== cor) {
           data[r][cat.idx.cor] = cor;
           changesMade = true;
        }
        // -------------------------------

        updated++;
      }
    }

    if (changesMade) {
      cat.sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
      // Limpa cache para que a nova cor apareça imediatamente na tela de Pacientes
      CacheService.getScriptCache().remove('CATALOG_MAP_V2');
    }

    logAuditAction_("UPDATE_CATALOG_INVENTORY", {
      updated: updated,
      team: rows.length > 0 ? rows[0].equipe : "N/A"
    });

    return { updated: updated };

  } catch (e) {
    Logger.log("Erro em updateCatalogInventory: " + e.message);
    throw new Error("Falha ao atualizar inventário: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Adiciona uma linha (aba Equipamentos): INATIVO por padrão */
function addCatalogRowNames(team) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    var cat = getCatalog_({ allowCreate: true });
    var newRow = ["", "", (team||""), "INATIVO", 0, 0, ""];
    var r = cat.sheet.getLastRow() + 1;
    cat.sheet.getRange(r, 1, 1, newRow.length).setValues([newRow]);
    return { row: r };
  } catch (e) {
    Logger.log("Erro em addCatalogRowNames: " + e.message);
    throw new Error("Falha ao adicionar linha: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Adiciona uma linha (aba Manutenção): ATIVO por padrão; aceita nome exibido */
function addCatalogRowInventory(team, equipNome) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    var cat = getCatalog_({ allowCreate: true });
    var nome = String(equipNome||"").trim();
    var newRow = ["", nome, (team||""), "ATIVO", 0, 0, ""];
    var r = cat.sheet.getLastRow() + 1;
    cat.sheet.getRange(r, 1, 1, newRow.length).setValues([newRow]);
    return { row: r };
  } catch (e) {
    Logger.log("Erro em addCatalogRowInventory: " + e.message);
    throw new Error("Falha ao adicionar linha: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

// ==================== Renderização (HTML / dados) ====================

function buildHtmlFromDbCurrent_(dbSheet, dateList, allData) {
  // A lógica para buscar as linhas continua a mesma
  // Passa 'allData' para a função filha, se existir
  var rows = getRowsFromDbCurrent_(dbSheet, dateList, {}, allData);
  
  // A única mudança é que agora chamamos a nova buildHtml_
  return buildHtml_(rows, { editable: true }); 
}

function buildHtmlFromSnapshots_(snapSheet, date) {
  var rows = getRowsFromSnapshot_(snapSheet, date);
  // Agora passamos a opção 'editable: false'
  return buildHtml_(rows, { editable: false });
}

function getRowsFromDbCurrent_(dbSheet, dateList, options, allData) {
  options = options || {};
  var strictMode = !!options.strict; // false por padrão

  var catalog = getCatalog_({ allowCreate: false });
  // Se 'allData' não for fornecido, lê da planilha (comportamento antigo)
  var db = allData || dbSheet.getDataRange().getValues();
  var header = db[0];
  
  // ↓↓↓ ERRO ESTAVA AQUI - FALTAVA "var col = {" ↓↓↓
  var col = {
    ID: header.indexOf("ID"),
    Data: header.indexOf("Data"),
    DataKey: header.indexOf("DataKey"),
    Hora: header.indexOf("Hora"),
    Cirurgiao: header.indexOf("Cirurgiao"),
    Paciente: header.indexOf("Paciente"),
    DtNascimento: header.indexOf("DtNascimento"),
    Procedimento: header.indexOf("Procedimento"),
    Sala: header.indexOf("Sala"),
    Equipamento: header.indexOf("Equipamento"),
    EquipamentoKey: header.indexOf("EquipamentoKey"),
    DuracaoMin: header.indexOf("DuracaoMin"),
    Atendimento: header.indexOf("Atendimento"),
    Observacao: header.indexOf("Observacao"),
    ObservacaoPlanilha: header.indexOf("ObservacaoPlanilha"),
    Active: header.indexOf("Active")
  };
  // ↑↑↑ ERRO ESTAVA AQUI - FALTAVA O "};" ↑↑↑

  var allow = {};
  var datas = [];
  if (dateList && dateList.length) {
    dateList.forEach(function(d){ allow[dateKey_(d)] = true; if (datas.indexOf(d) < 0) datas.push(d); });
  } else {
    datas = getActiveDates_(dbSheet, db); // Passa 'db' para evitar re-leitura
    datas.forEach(function(d){ allow[dateKey_(d)] = true; });
  }

  var rows = [];
  for (var i = 1; i < db.length; i++) {
    var row = db[i];
    if (!isTrue_(row[col.Active])) continue;
    var dKey = toKeyString_(row[col.DataKey]);
    if (dateList && dateList.length && !allow[dKey]) continue;

    var eqDisp = row[col.Equipamento] || "";
    var eqKey  = normalizeForKey_(row[col.EquipamentoKey] || "");
    var rec = catalog.map[eqKey] || catalog.map[normalizeForKey_(eqDisp)];
    
    var displayEq = "";
    var avail = 0;
    var shouldShowInSemEquipamento = false;

    if (!rec) {
      if (strictMode) {
        continue;
      } else {
        rec = { desc: eqDisp, ativo: true, equipe: TEAM_FILTER_CANON, quantidade: 0, manutencao: 0 };
      }
    }

    // Se o equipamento está INATIVO ou não é das equipes monitoradas (Eng ou CME), vai para "Sem Equipamentos"
    var team = normalizeTeam_(rec.equipe);
    // Adicionamos 'CME' na validação abaixo
    if (!rec.ativo || (team !== TEAM_FILTER_CANON && team !== 'CME')) {
      displayEq = "";
      avail = 0;
      shouldShowInSemEquipamento = true;
    } else {
      displayEq = rec.desc || eqDisp;
      avail = Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0));
    }

    rows.push({
      id: row[col.ID],
      data: toDisplayDate_(row[col.Data]),
      dataKey: dKey || dateKey_(toDisplayDate_(row[col.Data])),
      hora: toDisplayTime_(row[col.Hora]),
      cir: row[col.Cirurgiao],
      paciente: row[col.Paciente] || "",
      dtNasc: row[col.DtNascimento],
      proc: row[col.Procedimento] || "",
      dur: Number(row[col.DuracaoMin] || 0),
      sala: row[col.Sala],
      eq: displayEq,
      team: normalizeTeam_(rec.equipe), // <--- NOVA PROPRIEDADE
      atendimento: row[col.Atendimento] || "",
      obs: row[col.Observacao] || "",
      obsPlanilha: row[col.ObservacaoPlanilha] || "",
      avail: avail
    });
  }

  rows.sort(function(a,b){
    var A = (a.dataKey || "") + " " + (a.hora || "") + " " + (a.cir || "");
    var B = (b.dataKey || "") + " " + (b.hora || "") + " " + (b.cir || "");
    return A.localeCompare(B);
  });

  return rows;
}
function getRowsFromSnapshot_(snapSheet, date, options) {
  options = options || {};
  var strictMode = !!options.strict; // false por padrão

  var catalog = getCatalog_({ allowCreate: false }); // só leitura
  var lastRow = snapSheet.getLastRow();
  if (lastRow < 2) return [];

  // 1. Lê apenas a coluna 'Data' para encontrar os índices do bloco da data correspondente (Performance)
  var datesColumn = snapSheet.getRange(1, 1, lastRow, 1).getValues();
  var startRow = -1;
  var endRow = -1;
  var target = date;

  for (var i = 1; i < datesColumn.length; i++) {
    if (toDisplayDate_(datesColumn[i][0]) === target) {
      if (startRow === -1) {
        startRow = i + 1; // 1-based
      }
      endRow = i + 1;
    }
  }

  if (startRow === -1) return []; // Nenhuma linha correspondente encontrada

  // 2. Lê apenas as linhas correspondentes da planilha em lote
  var numRows = endRow - startRow + 1;
  var numCols = snapSheet.getLastColumn();
  var header = snapSheet.getRange(1, 1, 1, numCols).getValues()[0];
  var rowsData = snapSheet.getRange(startRow, 1, numRows, numCols).getValues();

  var snap = [header].concat(rowsData);
  var col = {
    Data: header.indexOf("Data"),
    SnapshotAt: header.indexOf("SnapshotAt"),
    Hora: header.indexOf("Hora"),
    Cirurgiao: header.indexOf("Cirurgiao"),
    Procedimento: header.indexOf("Procedimento"),
    DuracaoMin: header.indexOf("DuracaoMin"),
    Sala: header.indexOf("Sala"),
    Equipamento: header.indexOf("Equipamento"),
    Atendimento: header.indexOf("Atendimento"),
    Observacao: header.indexOf("Observacao")
  };

  var rows = [];
  for (var i = 1; i < snap.length; i++) {
    var r = snap[i];
    if (toDisplayDate_(r[col.Data]) !== target) continue;

    var eqDisp = r[col.Equipamento] || "";
    var rec = catalog.map[normalizeForKey_(eqDisp)];
    
    if (!rec) {
      if (strictMode) {
        continue;
      } else {
        continue;
      }
    }

    if (!rec.ativo) continue;
    if (normalizeTeam_(rec.equipe) !== TEAM_FILTER_CANON) continue;

    var displayEq = rec.desc || eqDisp;

    rows.push({
      id: "",
      data: toDisplayDate_(r[col.Data]),
      dataKey: dateKey_(toDisplayDate_(r[col.Data])),
      hora: toDisplayTime_(r[col.Hora]),
      cir: r[col.Cirurgiao],
      proc: r[col.Procedimento] || "",
      dur: Number(r[col.DuracaoMin] || 0),
      sala: r[col.Sala],
      eq: displayEq,
      atendimento: r[col.Atendimento] || "",
      obs: r[col.Observacao] || ""
    });
  }

  rows.sort(function(a,b){
    var A = (a.dataKey || "") + " " + (a.hora || "") + " " + (a.cir || "");
    var B = (b.dataKey || "") + " " + (b.hora || "") + " " + (b.cir || "");
    return A.localeCompare(B);
  });

  return rows;
}

/**
 * Monta o HTML usando o componente Acordeão (Accordion) do Bootstrap 5.
* Cada equipamento se torna um item expansível do acordeão.
 * @param {Array<Object>} rows Os dados a serem exibidos.
 * @param {Object} opts Opções, incluindo se a tabela é editável.
 * @returns {Object} Um objeto com o HTML do acordeão e metadados.
*/
// A função `buildHtml_` precisa ser substituída por esta versão
// que diferencia o modo editável do modo de apenas leitura.
/**
 * Monta o HTML usando o componente Acordeão (Accordion) do Bootstrap 5.
 * Cada equipamento se torna um item expansível do acordeão.
 */
function buildHtml_(rows, opts) {
  opts = opts || {};
  var editable = !!opts.editable;

  if (!rows || !rows.length) {
    return {
      html: '<div class="alert alert-secondary">Nenhum dado encontrado para a seleção atual.</div>',
      rowCount: 0,
      equipCount: 0,
      surgeryCount: 0,
      datas: []
    };
  }

  // Monta estrutura enriquecida PRIMEIRO
  var data = buildEnhancedData_(rows);
  
  // --- LÓGICA DE CONTAGEM ---
  var surgeryCount = 0;
  if (data && data.datas && data.datas.length > 0) {
    var cache = CacheService.getScriptCache();
    var totalFromCache = 0;
    data.datas.forEach(function(dateStr) {
      var cached = cache.get('SURGERY_COUNT_' + dateKey_(dateStr));
      if (cached) totalFromCache += parseInt(cached, 10);
    });
    if (totalFromCache > 0) {
      surgeryCount = totalFromCache;
    } else {
      var uniqueSurgeries = {};
      rows.forEach(function(r) {
        var surgeryKey = r.data + "|" + r.hora + "|" + r.cir + "|" + r.sala;
        uniqueSurgeries[surgeryKey] = true;
      });
      surgeryCount = Object.keys(uniqueSurgeries).length;
    }
  } else {
    var uniqueSurgeries = {};
    rows.forEach(function(r) {
      var surgeryKey = r.data + "|" + r.hora + "|" + r.cir + "|" + r.sala;
      uniqueSurgeries[surgeryKey] = true;
    });
    surgeryCount = Object.keys(uniqueSurgeries).length;
  }
  // ------------------------------------------------

  var grupos = data.grupos;
  var stats = data.stats;
  var alertas = data.alertas;
  
  var html = [];
  var accordionId = editable ? "accordionForecast" : "accordionHistory";

  // ========== PAINEL DE ALERTAS CRÍTICOS ==========
  if (editable && (alertas.critico.length > 0 || alertas.alerta.length > 0)) {
    html.push('<div class="alert alert-warning border-start border-warning border-4 mb-3" role="alert">');
    html.push('<div class="d-flex align-items-center mb-2">');
    html.push('<span class="material-symbols-outlined me-2" style="font-size: 1.5rem;">warning</span>');
    html.push('<h5 class="mb-0">Equipamentos que requerem atenção</h5>');
    html.push('</div>');
    
    if (alertas.critico.length > 0) {
      html.push('<div class="mb-2"><strong class="text-danger">🔴 Críticos (' + alertas.critico.length + '):</strong></div>');
      html.push('<ul class="mb-2">');
      alertas.critico.forEach(function(g) {
        var diff = g.peakUsage - g.disponivel;
        html.push('<li><strong>' + escapeHtml_(g.nome) + '</strong>: Pico de ' + g.peakUsage + ' usos, ' + g.disponivel + ' disponíveis <span class="text-danger">(Déficit: ' + diff + ')</span></li>');
      });
      html.push('</ul>');
    }
    
    if (alertas.alerta.length > 0) {
      html.push('<div class="mb-2"><strong class="text-warning">⚠️ Atenção (' + alertas.alerta.length + '):</strong></div>');
      html.push('<ul class="mb-0">');
      alertas.alerta.forEach(function(g) {
        html.push('<li><strong>' + escapeHtml_(g.nome) + '</strong>: Pico de ' + g.peakUsage + ' usos, ' + g.disponivel + ' disponíveis <span class="text-warning">(Uso no limite!)</span></li>');
      });
      html.push('</ul>');
    }
    
    html.push('</div>');
  }

  // ========== CARDS DE ESTATÍSTICAS (Modo Editável) ==========
  if (editable) {
    html.push('<div class="row g-3 mb-4">');
    // Card Total
    html.push('<div class="col-6 col-md-3"><div class="card border-0 shadow-sm filter-card" onclick="filterAccordionByStatus(\'all\')"><div class="card-body p-2"><div class="d-flex align-items-center"><div class="fs-2 me-2">📦</div><div class="flex-grow-1"><h5 class="mb-0">' + stats.total + '</h5><small class="text-muted">Total de Equipamentos</small></div></div></div></div></div>');
    // Card OK
    html.push('<div class="col-6 col-md-3"><div class="card border-0 shadow-sm bg-success-subtle filter-card" onclick="filterAccordionByStatus(\'ok\')"><div class="card-body p-2"><div class="d-flex align-items-center"><div class="fs-2 me-2">✅</div><div class="flex-grow-1"><h5 class="mb-0 text-success">' + stats.ok + '</h5><small class="text-muted">' + Math.round((stats.ok / stats.total) * 100) + '% OK</small></div></div></div></div></div>');
    // Card Alerta
    html.push('<div class="col-6 col-md-3"><div class="card border-0 shadow-sm bg-warning-subtle filter-card" onclick="filterAccordionByStatus(\'alerta\')"><div class="card-body p-2"><div class="d-flex align-items-center"><div class="fs-2 me-2">⚠️</div><div class="flex-grow-1"><h5 class="mb-0 text-warning">' + stats.alerta + '</h5><small class="text-muted">' + Math.round((stats.alerta / stats.total) * 100) + '% Atenção</small></div></div></div></div></div>');
    // Card Crítico
    html.push('<div class="col-6 col-md-3"><div class="card border-0 shadow-sm bg-danger-subtle filter-card" onclick="filterAccordionByStatus(\'critico\')"><div class="card-body p-2"><div class="d-flex align-items-center"><div class="fs-2 me-2">🔴</div><div class="flex-grow-1"><h5 class="mb-0 text-danger">' + stats.critico + '</h5><small class="text-muted">' + Math.round((stats.critico / stats.total) * 100) + '% Crítico</small></div></div></div></div></div>');
    html.push('</div>'); 
  }

  // ========== ACORDEÃO COM EQUIPAMENTOS ==========
  var eqNames = Object.keys(grupos).sort(function(a,b) {
    var gA = grupos[a];
    var gB = grupos[b];
    if (gA.isSemEquipamento && !gB.isSemEquipamento) return 1;
    if (!gA.isSemEquipamento && gB.isSemEquipamento) return -1;
    var orderMap = { critico: 0, alerta: 1, ok: 2, unknown: 3 };
    var orderA = orderMap[gA.status] || 3;
    var orderB = orderMap[gB.status] || 3;
    if (orderA !== orderB) return orderA - orderB;
    return a.localeCompare(b, 'pt-BR', { sensitivity: 'base' });
  });

  html.push('<div class="accordion" id="' + accordionId + '">');

  eqNames.forEach(function(eq, index) {
    var g = grupos[eq];
    var itens = g.itens;
    var isExpanded = true;
    
    var cardClass = '';
    if (g.status === 'critico') cardClass = ' border-danger';
    else if (g.status === 'alerta') cardClass = ' border-warning';
    else if (g.status === 'sem-equipamento') cardClass = ' border-secondary';
    
    html.push('<div class="accordion-item' + cardClass + '" data-status="' + g.status + '">');
    html.push('<h2 class="accordion-header" id="heading-' + accordionId + '-' + index + '">');
    html.push('<button class="accordion-button ' + (isExpanded ? '' : 'collapsed') + '" type="button" data-bs-toggle="collapse" data-bs-target="#collapse-' + accordionId + '-' + index + '" aria-expanded="' + isExpanded + '">');
    
    html.push('<span style="font-size: 1.2rem; margin-right: 8px;">' + g.icon + '</span>');
    html.push('<strong>' + escapeHtml_(eq) + '</strong>');
    
    if (editable) {
      if (g.status === 'sem-equipamento') {
        html.push('<span class="badge bg-secondary ms-2">' + g.statusText + '</span>');
      } else if (g.disponivel !== null) {
        var badgeClass = g.status === 'critico' ? 'bg-danger' : 
                          g.status === 'alerta' ? 'bg-warning text-dark' : 'bg-success';
        html.push('<span class="badge ' + badgeClass + ' ms-2">' + g.statusText + '</span>');
      }
    }
    
    html.push('<span class="ms-auto me-3 fw-normal text-muted">');
    html.push(g.usos + (g.usos === 1 ? ' uso' : ' usos'));
    if (editable && !g.isSemEquipamento && g.disponivel !== null) {
      html.push(' | ' + g.disponivel + ' disp.');
    }
    html.push('</span>');
    
    html.push('</button></h2>');
    
    html.push('<div id="collapse-' + accordionId + '-' + index + '" class="accordion-collapse collapse ' + (isExpanded ? 'show' : '') + '" data-bs-parent="#' + accordionId + '">');
    
    // --- INÍCIO DA TABELA NOVA (LAYOUT CORRIGIDO) ---
    html.push('<div class="accordion-body p-0">'); 
    html.push('<div class="table-responsive">');
    html.push('<table class="table table-hover table-sm mb-0 align-middle" style="table-layout: fixed; width: 100%; font-size: 0.85rem;">');
    
    html.push('<colgroup>');
    html.push('<col style="width: 8%;">');  // Data
    html.push('<col style="width: 6%;">');  // Hora
    html.push('<col style="width: 10%;">'); // Paciente (1º nome)
    html.push('<col style="width: 16%;">'); // Cirurgião
    html.push('<col style="width: 18%;">'); // Procedimento
    html.push('<col style="width: 18%;">'); // Equipamento
    html.push('<col style="width: 24%;">'); // Observação
    html.push('</colgroup>');

    html.push('<thead class="table-light"><tr>');
    html.push('<th>Data</th>');
    html.push('<th>Hora</th>');
    html.push('<th>Paciente</th>');
    html.push('<th>Cirurgião</th>');
    html.push('<th>Procedimento</th>');
    html.push('<th>Equipamento</th>');
    html.push('<th>Observação</th>');
    html.push('</tr></thead>');
    html.push('<tbody>');
    
    itens.forEach(function(it) {
      var primeiroNome = (it.paciente || "").split(" ")[0];
      
      html.push('<tr data-id="' + escapeHtml_(it.id) + '">');
      html.push('<td class="text-nowrap">' + escapeHtml_(it.data) + '</td>');
      html.push('<td class="text-nowrap fw-bold">' + escapeHtml_(it.hora) + '</td>');
      
      html.push('<td class="text-nowrap" data-bs-toggle="tooltip" title="' + escapeHtml_(it.paciente) + '">');
      html.push(escapeHtml_(primeiroNome));
      html.push('</td>');

      html.push('<td class="text-truncate" style="max-width: 1px;" data-bs-toggle="tooltip" title="' + escapeHtml_(it.cir) + '">' + escapeHtml_(it.cir) + '</td>');
      html.push('<td class="text-truncate" style="max-width: 1px;" data-bs-toggle="tooltip" title="' + escapeHtml_(it.proc) + '">' + escapeHtml_(it.proc) + '</td>');
      html.push('<td class="text-truncate" style="max-width: 1px;" data-bs-toggle="tooltip" title="' + escapeHtml_(it.eq) + '">' + escapeHtml_(it.eq) + '</td>');
      
      if (editable) {
        html.push('<td><textarea class="form-control obs-input" rows="1" style="font-size: 0.85rem; resize: vertical; min-height: 28px;">' + escapeHtml_(it.obs) + '</textarea></td>');
      } else {
        html.push('<td class="text-truncate" style="max-width: 150px;" title="' + escapeHtml_(it.obs) + '">' + escapeHtml_(it.obs) + '</td>');
      }
      
      html.push('</tr>');
    });


    html.push('</tbody></table>');
    html.push('</div>'); // fecha table-responsive
    html.push('</div></div>');
    // --- FIM DA TABELA NOVA ---

    html.push('</div>'); // fecha accordion-item
  });

  html.push('</div>'); // fecha accordion

  return {
    html: html.join(''),
    rowCount: rows.length,
    equipCount: eqNames.length,
    surgeryCount: surgeryCount,
    datas: data.datas
  };
}

/**
 * Monta estrutura de dados enriquecida com classificação de alertas
 * @param {Array} rows - Linhas já filtradas
 * @returns {Object} - Estrutura completa com alertas, grupos e estatísticas
 */
/**
 * Monta estrutura de dados enriquecida com classificação de alertas
 * @param {Array} rows - Linhas já filtradas
 * @returns {Object} - Estrutura completa com alertas, grupos e estatísticas
 */
/**
 * Monta estrutura de dados enriquecida com classificação de alertas
 * @param {Array} rows - Linhas já filtradas
 * @returns {Object} - Estrutura completa com alertas, grupos e estatísticas
 */
/** AUXILIAR: Calcula conflitos e uso de equipamentos */
/** * GERA OS DADOS PARA AMBAS AS PÁGINAS (CURRENT E PATIENTS)
 * Correção: Agora retorna 'stats' e 'datas' que a página principal exige.
 */
function buildEnhancedData_(rows) {
  // Se não tiver linhas, retorna estrutura vazia mas completa para não dar erro de undefined
  if (!rows || !rows.length) {
    return {
      grupos: {},
      alertas: { critico: [], alerta: [], ok: [] },
      stats: { total: 0, critico: 0, alerta: 0, ok: 0 }, // <--- FALTAVA ISSO
      datas: [] // <--- FALTAVA ISSO
    };
  }

  var grupos = {};
  var alertas = { critico: [], alerta: [], ok: [] };
  
  // 1. Agrupa
  rows.forEach(function(it) {
    var eq = (it.eq && String(it.eq).trim()) ? it.eq : "Sem Equipamentos";
    if (!grupos[eq]) {
      grupos[eq] = {
        nome: eq,
        itens: [],
        usos: 0,
        disponivel: typeof it.avail === 'number' ? it.avail : null,
        isSemEquipamento: !it.eq || it.eq.trim() === ""
      };
    }
    grupos[eq].itens.push(it);
    grupos[eq].usos++;
  });

  // 2. Classifica (Simulação)
  var eqNames = Object.keys(grupos);
  eqNames.forEach(function(eq) {
    var g = grupos[eq];
    // Garanta que calculateTimelineStatus_ existe no seu código!
    var sim = calculateTimelineStatus_(g.itens, g.disponivel, g.isSemEquipamento);
    
    g.status = sim.status;
    g.icon = sim.icon;
    g.statusText = sim.statusText;
    g.peakUsage = sim.peakUsage;

    if (g.status === 'critico') alertas.critico.push(g);
    else if (g.status === 'alerta') alertas.alerta.push(g);
    else if (g.status === 'ok') alertas.ok.push(g);
  });

  // 3. Calcula Estatísticas (O QUE ESTAVA FALTANDO E QUEBROU A HOME)
  var stats = {
    total: eqNames.filter(function(eq) { return !grupos[eq].isSemEquipamento; }).length,
    critico: alertas.critico.length,
    alerta: alertas.alerta.length,
    ok: alertas.ok.length
  };

  // 4. Lista de Datas Únicas
  var datasSet = {};
  rows.forEach(function(r) { if (r.data) datasSet[r.data] = true; });
  var datas = Object.keys(datasSet).sort(function(a,b) { 
    return dateKey_(a).localeCompare(dateKey_(b)); 
  });

  return {
    grupos: grupos,
    alertas: alertas,
    stats: stats, // <--- Agora existe!
    datas: datas  // <--- Agora existe!
  };
}
// ==================== Snapshots (1 por dia) ====================

function createOneDaySnapshot_(snapSheet, dbSheet, ddmmyyyy) {
  // Esta função é chamada por finalizeDate() que já possui um lock.
  
  // Princípio 1: Refatorado para não usar deleteRow em loop
  var data = snapSheet.getDataRange().getValues();
  var header = data.length > 0 ? data[0] : null;
  var col = { Data: (header ? header.indexOf("Data") : 0) };

  var dataToKeep = [];
  if (header) {
    dataToKeep.push(header); // Mantém o cabeçalho
  }

  if (data.length > 1) {
    for (var i = 1; i < data.length; i++) {
      if (toDisplayDate_(data[i][col.Data]) !== ddmmyyyy) {
        dataToKeep.push(data[i]);
      }
    }
  }

  // Coleta linhas ativas do dia no DB (com filtro de catálogo)
  var rows = getRowsFromDbCurrent_(dbSheet, [ddmmyyyy]);
  
  var snapAt = Utilities.formatDate(nowInTz_(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  var append = rows.map(function(r){
    return [r.data, snapAt, r.hora, r.cir, r.proc, r.dur, r.sala, r.eq, r.atendimento, r.obs];
  });

  // Junta os dados antigos (filtrados) e os novos
  var finalData = dataToKeep.concat(append);

  // Princípio 1: Escrita em lote
  snapSheet.clearContents(); // Limpa a aba inteira
  if (finalData.length > 0) {
    // Re-escreve tudo de uma vez
    snapSheet.getRange(1, 1, finalData.length, finalData[0].length).setValues(finalData);
  } else if (header) {
    // Garante que o header exista se tudo estiver vazio
    ensureSnapHeader_(snapSheet);
  }
}

function archiveDayInDb_(dbSheet, ddmmyyyy) {
  // Esta função é chamada por finalizeDate() que já possui um lock.

  // Operação em lote: remove fisicamente as linhas para manter o banco leve
  var all = dbSheet.getDataRange().getValues();
  var header = all[0];
  var col = {
    DataKey: header.indexOf("DataKey")
  };
  var dKey = dateKey_(ddmmyyyy);
  var rowsToKeep = [header];
  var changesMade = false;

  // Filtra as linhas na memória
  for (var i = 1; i < all.length; i++) {
    var key = toKeyString_(all[i][col.DataKey]);
    if (key === dKey) {
      changesMade = true;
    } else {
      rowsToKeep.push(all[i]);
    }
  }

  // Escrita em lote se houverem alterações
  if (changesMade) {
    dbSheet.clearContents();
    dbSheet.getRange(1, 1, rowsToKeep.length, header.length).setValues(rowsToKeep);

    CacheService.getScriptCache().remove('ACTIVE_DATES_LIST');
  }
}

// ==================== Utilidades ====================

/**
 * OTIMIZADO: Busca datas ativas usando Cache e leitura seletiva de colunas.
 */
/**
 * OTIMIZADO E SEGURO: Busca datas ativas usando Cache e leitura seletiva.
 */
/**
 * CORREÇÃO DE PERFORMANCE: Leitura Otimizada de Colunas
 * Lê apenas as colunas 'Data' e 'Active' para evitar travamento/timeout.
 */
function getActiveDates_(dbSheet, allData) {
  // 1. Tenta Cache primeiro (Rápido)
  var cache = CacheService.getScriptCache();
  if (!allData) {
    try {
      var cached = cache.get('ACTIVE_DATES_LIST');
      if (cached) return JSON.parse(cached);
    } catch (e) { /* ignora erro de cache */ }
  }

  var dataValues = [];
  var activeValues = null;
  
  // 2. Estratégia de Leitura
  if (allData) {
    // CENÁRIO A: Dados já vieram prontos (ex: logo após upload)
    var header = allData[0];
    var colData = header.indexOf("Data");
    var colActive = header.indexOf("Active");
    
    // Extrai os arrays da matriz
    dataValues = allData.map(function(r) { return r[colData]; });
    if (colActive > -1) {
      activeValues = allData.map(function(r) { return r[colActive]; });
    }
  } else {
    // CENÁRIO B: Leitura direta da planilha (O gargalo original)
    var lastRow = dbSheet.getLastRow();
    if (lastRow < 2) return [];

    // Lê apenas o cabeçalho para descobrir índices
    var header = dbSheet.getRange(1, 1, 1, dbSheet.getLastColumn()).getValues()[0];
    var idxData = header.indexOf("Data");
    var idxActive = header.indexOf("Active");

    if (idxData === -1) return []; // Sem coluna de data, retorna vazio

    // --- OTIMIZAÇÃO AQUI ---
    // Lê SOMENTE a coluna de Datas (muito rápido)
    // range(linha_ini, col_ini, total_linhas, total_cols)
    dataValues = dbSheet.getRange(1, idxData + 1, lastRow, 1).getValues().map(function(r){ return r[0]; });
    
    // Lê SOMENTE a coluna Active (se existir)
    if (idxActive > -1) {
      activeValues = dbSheet.getRange(1, idxActive + 1, lastRow, 1).getValues().map(function(r){ return r[0]; });
    }
  }

  // 3. Processamento e Filtro (Rápido pois está na memória)
  var set = {};
  // Começa do índice 1 para pular o cabeçalho
  for (var i = 1; i < dataValues.length; i++) {
    // Verifica se está ativo
    var isActive = activeValues ? isTrue_(activeValues[i]) : true;
    
    if (isActive) {
      var d = toDisplayDate_(dataValues[i]);
      if (d) set[d] = true;
    }
  }
  
  // Ordena as datas
  var result = Object.keys(set).sort(function(a,b){ return dateKey_(a).localeCompare(dateKey_(b)); });

  // 4. Atualiza o Cache
  if (!allData && result.length > 0) {
    try { cache.put('ACTIVE_DATES_LIST', JSON.stringify(result), 21600); } catch(e){}
  }

  return result;
}

function getSnapshotDates_(snapSheet) {
  var s = snapSheet.getDataRange().getValues();
  if (s.length < 2) return [];
  var set = {};
  for (var i = 1; i < s.length; i++) {
    var d = toDisplayDate_(s[i][0]);
    if (d) set[d] = true;
  }
  return Object.keys(set).sort(function(a,b){ return dateKey_(a).localeCompare(dateKey_(b)); });
}

function csvEscape_(s) {
  s = String(s == null ? "" : s);
  if (s.indexOf('"') >= 0 || s.indexOf(';') >= 0 || s.indexOf('\n') >= 0) {
    return '"' + s.replace(/"/g, '""') + '"';
  }
  return s;
}

function unique_(arr) {
  var m = {}; arr.forEach(function(x){ m[x] = true; });
  return Object.keys(m).sort(function(a,b){ return dateKey_(a).localeCompare(dateKey_(b)); });
}

function nowInTz_() { return new Date(Utilities.formatDate(new Date(), TIMEZONE, "yyyy/MM/dd HH:mm:ss")); }

function normalizeTeam_(s) {
  s = (s || "").toString().trim();
  if (!s) return "";
  s = s.normalize ? s.normalize('NFD').replace(/[\u0300-\u036f]/g, '') : s;
  return s.toUpperCase();
}

function parseAtivo_(v) {
  if (v === true) return true;
  if (v === false || v == null || v === "") return false;
  var s = String(v).trim().toUpperCase();
  if (s === "ATIVO") return true;
  if (s === "INATIVO") return false;
  return isTrue_(v);
}

// ---------- Normalização / chaves ----------

function guessSpreadsheetMime_(filename) {
  var name = (filename || "").toLowerCase();
  if (name.endsWith(".xlsx")) return "application/vnd.openxmlformats-officedocument.spreadsheetml.sheet";
  if (name.endsWith(".xls"))  return "application/vnd.ms-excel";
  return "application/octet-stream";
}

function safeCell_(v) { return v == null ? "" : String(v).trim(); }

function indexColumns_(header, requiredNames) {
  var map = {};
  requiredNames.forEach(function(label) {
    var idx = findColIndex_(header, label);
    if (idx === -1) throw new Error("Coluna obrigatória não encontrada: '" + label + "'.");
    map[label] = idx;
  });
  return map;
}

function findColIndex_(header, label) {
  var target = normalize_(label);
  for (var i = 0; i < header.length; i++) {
    var h = normalize_(header[i] || "");
    if (h === target) return i;
  }
  for (var j = 0; j < header.length; j++) {
    var h2 = normalize_(header[j] || "");
    if (h2.indexOf(target) >= 0 || target.indexOf(h2) >= 0) return j;
  }
  return -1;
}

function normalize_(s) {
  s = (s || "").toString().toLowerCase().trim();
  s = s.normalize ? s.normalize('NFD').replace(/[\u0300-\u036f]/g, '') : s;
  return s.replace(/\s+/g, ' ');
}

function normalizeForKey_(s) {
  s = (s || "").toString().toLowerCase();
  s = s.normalize ? s.normalize('NFD').replace(/[\u0300-\u036f]/g, '') : s;
  s = s.replace(/\s*\(\d+\)\s*$/g, '');      // remove APENAS (1), (2), (3) etc no fim
  s = s.replace(/[^a-z0-9 ]+/g, ' ');          // remove símbolos (** / - _ etc)
  s = s.replace(/\s+/g, ' ').trim();
  return s;
}

function formatDateDisplay_(s) {
  if (!s) return "";
  s = String(s).trim();
  
  // Tenta extrair apenas a parte da data (remove hora se houver no final, ex: "2026-05-27 00:00:00")
  s = s.replace(/\s+\d{1,2}:\d{2}(:\d{2})?$/, '').trim();
  
  // Divide por separadores não-dígitos (/, -, ., etc.)
  var parts = s.split(/[^\d]+/).filter(Boolean);
  if (parts.length < 3) return s; // Se não tem pelo menos 3 partes, retorna original
  
  var day, month, year;
  var p1 = parts[0];
  var p2 = parts[1];
  var p3 = parts[2];
  
  var n1 = parseInt(p1, 10);
  var n2 = parseInt(p2, 10);
  var n3 = parseInt(p3, 10);
  
  if (p1.length === 4) {
    // Formato YYYY-MM-DD ou YYYY/MM/DD
    year = n1;
    month = n2;
    day = n3;
  } else {
    // Formato com dia e mês primeiro (DD/MM/YYYY ou MM/DD/YYYY)
    // Se o segundo número (n2) for maior que 12, então é MM/DD/YYYY (americano)
    // Exemplo: 05/27/2026 -> n1=5, n2=27 -> day=27, month=5
    if (n2 > 12) {
      day = n2;
      month = n1;
    } else {
      // Caso contrário, assume o padrão nacional DD/MM/YYYY
      day = n1;
      month = n2;
    }
    year = n3;
  }
  
  // Garante que o ano tem 4 dígitos
  var yStr = String(year);
  if (yStr.length === 2) {
    year = parseInt("20" + yStr, 10);
  }
  
  return pad2_(day) + "/" + pad2_(month) + "/" + year;
}

function resolveDateValues_(rawDates, displayValues, idxDataCol) {
  var dateObjects = [];
  var monthCounts = {};
  var dayCounts = {};
  
  for (var i = 1; i < rawDates.length; i++) {
    var v = rawDates[i];
    if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v)) {
      dateObjects.push(v);
      var m = v.getMonth() + 1;
      var d = v.getDate();
      monthCounts[m] = (monthCounts[m] || 0) + 1;
      dayCounts[d] = (dayCounts[d] || 0) + 1;
    }
  }
  
  // Determina o mês dominante ou se as datas estão invertidas
  var dominantMonth = 4; // default para abril
  var maxMonthCount = 0;
  for (var m in monthCounts) {
    if (monthCounts[m] > maxMonthCount) {
      maxMonthCount = monthCounts[m];
      dominantMonth = parseInt(m, 10);
    }
  }
  
  var swapped = false;
  var uniqueDays = Object.keys(dayCounts).length;
  var uniqueMonths = Object.keys(monthCounts).length;
  
  // Se os dias são muito constantes (ex: todos 4 ou 5) mas os meses variam, estão invertidos
  if (uniqueDays <= 2 && uniqueMonths > uniqueDays && uniqueMonths > 1) {
    swapped = true;
    // O mês dominante real é o dia constante
    var maxDayCount = 0;
    for (var d in dayCounts) {
      if (dayCounts[d] > maxDayCount) {
        maxDayCount = dayCounts[d];
        dominantMonth = parseInt(d, 10);
      }
    }
  }
  
  var formattedDates = [];
  for (var i = 0; i < rawDates.length; i++) {
    if (i === 0) {
      formattedDates.push("");
      continue;
    }
    
    var v = rawDates[i];
    var disp = displayValues[i] ? displayValues[i][idxDataCol] : "";
    
    if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v)) {
      var d = v.getDate();
      var m = v.getMonth() + 1;
      var y = v.getFullYear();
      
      // Se detectamos inversão global OU se este objeto específico está fora do mês dominante
      // mas trocando dia e mês ele cai no mês dominante, nós invertemos.
      if (swapped || (m !== dominantMonth && d === dominantMonth && m <= 12)) {
        formattedDates.push(pad2_(m) + "/" + pad2_(d) + "/" + y);
      } else {
        formattedDates.push(pad2_(d) + "/" + pad2_(m) + "/" + y);
      }
    } else {
      // Se for string, limpa e padroniza
      formattedDates.push(formatDateDisplay_(disp || v));
    }
  }
  return formattedDates;
}

function formatTimeDisplay_(s) {
  if (!s) return "";
  s = String(s).trim();
  var m = s.match(/(\d{1,2}):(\d{2})(?::\d{2})?/); if (m) return pad2_(m[1])+":"+m[2];
  if (/^\d{3,4}$/.test(s)) { var h = s.length===3 ? s.substring(0,1) : s.substring(0,2); var min = s.slice(-2); return pad2_(h)+":"+min; }
  return s;
}
function toDisplayDate_(v) {
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v)) {
    return Utilities.formatDate(v, TIMEZONE, "dd/MM/yyyy");
  }
  return formatDateDisplay_(v);
}
function toDisplayTime_(v) {
  if (Object.prototype.toString.call(v) === "[object Date]" && !isNaN(v)) {
    return Utilities.formatDate(v, TIMEZONE, "HH:mm");
  }
  return formatTimeDisplay_(v);
}
function dateKey_(ddmmyyyy) {
  var m = (ddmmyyyy||"").match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  return m ? (m[3] + m[2] + m[1]) : (ddmmyyyy||"");
}
function pad2_(n) { return ("0"+n).slice(-2); }
function makeId_(dateKey, hora, cir, sala, equipKey) {
  var normalizedCir = normalizeForKey_(cir);
  var normalizedSala = normalizeForKey_(sala);
  var normalizedHora = (hora||"").toLowerCase().trim();
  var payload = [dateKey, normalizedHora, normalizedCir, normalizedSala, equipKey||""].join("|");
  var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, payload);
  return digest.map(function(b){ var h=(b&0xFF).toString(16); return h.length===1?'0'+h:h; }).join('');
}
function splitEquipamentos_(txt, stripQuantities) {
  if (!txt) return [];
  var parts = txt.split(",").map(function(p){ return p.trim(); }).filter(Boolean);
  var out = [];
  parts.forEach(function(p) {
    p = p.replace(/\s+/g, ' ');
    p = p.replace(/\s*\(\s*/g, ' (').replace(/\s*\)\s*/g, ')');
    if (stripQuantities) p = p.replace(/\s*\([^)]*\)\s*$/,'').trim();
    if (p) out.push(p);
  });
  return out;
}
function escapeHtml_(s) {
  return String(s)
    .replace(/&/g,'&amp;')
    .replace(/</g,'&lt;')
    .replace(/>/g,'&gt;')
    .replace(/"/g,'&quot;')
    .replace(/'/g,'&#39;');
}
function isTrue_(v) {
  if (v === true) return true;
  if (v === false || v == null) return false;
  var s = String(v).trim().toUpperCase();
  return s === "TRUE" || s === "VERDADEIRO" || s === "1";
}
function isFalse_(v) {
  if (v === false) return true;
  if (v == null) return false;
  var s = String(v).trim().toUpperCase();
  return s === "FALSE" || s === "FALSO" || s === "0";
}
function toKeyString_(v) {
  if (v == null) return "";
  var s = String(v).trim();
  if (/^\d+(\.0+)?$/.test(s)) s = s.split('.')[0];
  return s;
}

/** Adiciona linha na aba Equipamentos (com equipe informada) — INATIVO por padrão */
// endpoint público (usa lock)
function addEquipRow(team) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    var cat = getCatalog_({ allowCreate: true });
    var newRow = ["", "", String(team||""), "INATIVO", 0, 0, ""];
    var r = cat.sheet.getLastRow() + 1;
    cat.sheet.getRange(r, 1, 1, newRow.length).setValues([newRow]);
    return { row: r };
  } catch (e) {
    Logger.log("Erro em addEquipRow: " + e.message);
    throw new Error("Falha ao adicionar linha: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Adiciona linha na aba Manutenção (com equipe informada) — ATIVO por padrão */
// endpoint público (usa lock)
function addInventoryRow(team) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    var cat = getCatalog_({ allowCreate: true });
    var newRow = ["", "", String(team||""), "ATIVO", 0, 0, ""];
    var r = cat.sheet.getLastRow() + 1;
    cat.sheet.getRange(r, 1, 1, newRow.length).setValues([newRow]);
    return { row: r };
  } catch (e) {
    Logger.log("Erro em addInventoryRow: " + e.message);
    throw new Error("Falha ao adicionar linha: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** ====================== UTILIZAÇÕES POR HORÁRIO ======================= */

/**
 * Gera a matriz de utilizações por horário para um dia.
 * params = { mode: 'current'|'snapshot', date: 'dd/MM/yyyy' }
 * Retorna { html, meta }
 */
function getUsageByHour(params) {
  try {
    params = params || {};
    var mode = (params.mode || 'current');
    var date = params.date; // dd/MM/yyyy

    // getDbSpreadsheet_() foi substituída por getOrCreateDb_()
    var db = getOrCreateDb_(); 
    var dbSheet   = db.dbSheet;
    var snapSheet = db.snapSheet;

    if (!date) {
      var dates = getAvailableDates('current');
      date = dates && dates.length ? dates[0] : null;
    }
    if (!date) {
      return { html: '<p class="muted">Sem dados para montar a visão.</p>', meta: {equipamentos:0, horarios:0, total:0, date:null} };
    }

    // 1) Linhas do dia (já filtradas por equipe + ATIVO via funções Strict)
    var rows = (mode === 'snapshot')
      ? getRowsFromSnapshot_(snapSheet, date, { strict: true })
      : getRowsFromDbCurrent_(dbSheet, [date], { strict: true });

    // 2) Lista de TODOS os equipamentos ATIVOS da equipe no catálogo
    var activeEqList = getActiveEquipNamesForTeam_(); // nomes exibidos (desc)

    // 3) Monta matriz a partir das linhas existentes
    var M = buildUsageMatrix_(rows);

    // 4) Garante que TODOS os ativos do catálogo apareçam (mesmo com 0 em todos horários)
    var have = {};
    (M.equipList || []).forEach(function(n){ have[n] = true; });
    
    activeEqList.forEach(function(eq){
      if (!have[eq]) {
        // cria linha vazia
        M.counts[eq] = {};
        M.rowTotals[eq] = 0;
        (M.equipList || (M.equipList = [])).push(eq);
      }
    });

    // 5) Ordena a lista final de equipamentos (pt-BR)
    if (M.equipList) {
      M.equipList.sort(function(a,b){ return a.localeCompare(b, 'pt-BR', { sensitivity:'base' }); });
    }

    // 6) HTML
    var html = buildUsageHtml_(M, date);

    return {
      html: html,
      meta: {
        equipamentos: M.equipList ? M.equipList.length : 0,
        horarios: M.timeList ? M.timeList.length : 0,
        total: M.grandTotal,
        date: date
      }
    };
  } catch (e) {
    Logger.log("Erro em getUsageByHour: " + e.message);
    throw new Error("Falha ao gerar utilizações: " + e.message);
  }
}


/** Constrói a matriz (listas ordenadas e contagens) a partir das linhas já filtradas por data/equipe/ativo */
function buildUsageMatrix_(rows) {
  var setEq = {};
  var setT = {};
  var normTime = function (t) { return toDisplayTime_(t); };

  rows.forEach(function(r){
    var eq = (r.eq || '').trim();
    var hhmm = normTime(r.hora || '');
    if (!eq || !hhmm) return;
    setEq[eq] = true;
    setT[hhmm] = true;
  });

  var equipList = Object.keys(setEq).sort(function(a,b){ return a.localeCompare(b, 'pt-BR'); });
  var timeList = Object.keys(setT).sort(function(a,b){ return timeToMinutes_(a) - timeToMinutes_(b); });

  // contagens
  var counts = {};   // counts[eq][time] -> n
  var rowTotals = {}; // por equipamento
  var colTotals = {}; // por horário
  var grandTotal = 0;

  equipList.forEach(function(eq){ counts[eq] = {}; rowTotals[eq] = 0; });
  timeList.forEach(function(h){ colTotals[h] = 0; });

  rows.forEach(function(r){
    var eq = (r.eq || '').trim();
    var h  = normTime(r.hora || '');
    if (!eq || !h) return;
    if (!counts[eq][h]) counts[eq][h] = 0;
    counts[eq][h] += 1;
    rowTotals[eq] += 1;
    colTotals[h] += 1;
    grandTotal += 1;
  });

  return { equipList: equipList, timeList: timeList, counts: counts, rowTotals: rowTotals, colTotals: colTotals, grandTotal: grandTotal };
}

/**
 * Abrevia nomes de equipamentos apenas para impressão (economiza espaço)
 * @param {string} name - Nome completo do equipamento
 * @returns {string} - Nome abreviado
 */
function abbreviateForPrint_(name) {
  if (!name) return "";
  
  var abbrev = String(name)
    // COM/SEM FLUORESCENCIA
    .replace(/\bCOM FLUORESCENCIA\b/gi, "C/ FLUORESC.")
    .replace(/\bSEM FLUORESCENCIA\b/gi, "S/ FLUORESC.")
    // ULTRASSÔNICO
    .replace(/\bULTRASS[ÔO]NICO\b/gi, "ULTRASS.")
    // Outras abreviações comuns (opcional)
    .replace(/\bEQUIPAMENTO\b/gi, "EQUIP.")
    .replace(/\bESTEREOSC[ÓO]PICO\b/gi, "ESTEREOSCÓP.");
  
  return abbrev;
}

/** HTML da tabela pivot de utilizações */
function buildUsageHtml_(M, date) {
  var eqs = M.equipList || [], times = M.timeList || [], c = M.counts || {};

  var h = [];
  h.push('<div class="usage-wrap">');
  h.push('<table class="usage-table">');
  // colgroup: primeira coluna larga, horários estreitos, última para Total
  h.push('<colgroup>');
  h.push('<col style="width: 28%;">');
  times.forEach(function(){ h.push('<col style="width: 72px;">'); });
  h.push('<col style="width: 84px;">');
  h.push('</colgroup>');

  // header
  h.push('<thead><tr>');
  h.push('<th class="left">Equipamento</th>');
  times.forEach(function(t){ h.push('<th class="center">'+ escapeHtml_(t) +'</th>'); });
  h.push('<th class="center">Total</th>');
  h.push('</tr></thead>');

  // body
  h.push('<tbody>');
  eqs.forEach(function(eq){
    h.push('<tr>');
    h.push('<td class="left">'+ escapeHtml_(abbreviateForPrint_(eq)) +'</td>');
    var rowTotal = 0;
    times.forEach(function(t){
      var n = (c[eq] && c[eq][t]) ? c[eq][t] : 0;
      rowTotal += n;
      h.push('<td class="center">'+ (n ? n : '') +'</td>');
    });
    h.push('<td class="center strong">'+ (rowTotal ? rowTotal : '') +'</td>');
    h.push('</tr>');
  });
  h.push('</tbody>');

  // footer (totais por horário)
  h.push('<tfoot><tr>');
  h.push('<th class="left">Total</th>');
  times.forEach(function(t){
    var n = M.colTotals[t] || 0;
    h.push('<th class="center strong">'+ (n ? n : '') +'</th>');
  });
  h.push('<th class="center strong">'+ (M.grandTotal ? M.grandTotal : '') +'</th>');
  h.push('</tr></tfoot>');

  h.push('</table></div>');
  return h.join('');
}

/** Converte "HH:mm" para minutos para ordenar corretamente */
function timeToMinutes_(s) {
  if (!s) return 0;
  var m = String(s).match(/^(\d{1,2}):(\d{2})$/);
  if (!m) return 0;
  return parseInt(m[1],10)*60 + parseInt(m[2],10);
}

/**
 * Abre (ou cria) a planilha do banco (ex.: "ForecastDB") e devolve o Spreadsheet.
 * (Função foi depreciada e substituída por getOrCreateDb_ que já faz caching de ID)
 */
function getDbSpreadsheet_() {
  return getOrCreateDb_().ss;
}

function getNotesSheets_() {
  var db = getOrCreateDb_();
  var ss = db.ss;

  var dayNotes = ss.getSheetByName(DAY_NOTES_SHEET_NAME);
  if (!dayNotes) dayNotes = ss.insertSheet(DAY_NOTES_SHEET_NAME);
  ensureDayNotesHeader_(dayNotes);

  var snapNotes = ss.getSheetByName(SNAP_NOTES_SHEET_NAME);
  if (!snapNotes) snapNotes = ss.insertSheet(SNAP_NOTES_SHEET_NAME);
  ensureSnapNotesHeader_(snapNotes);

  return { ss: ss, dayNotes: dayNotes, snapNotes: snapNotes };
}

function ensureDayNotesHeader_(sheet) {
  var header = ["Date","DateKey","Note","UpdatedAt"];
  var rng = sheet.getRange(1,1,1,header.length);
  var vals = rng.getValues()[0];
  var same = header.every(function(h,i){ return vals[i] === h; });
  if (!same) {
    // Lock necessário para reescrever o header
    var lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT);
    try {
      // re-valida
      vals = sheet.getRange(1,1,1,header.length).getValues()[0];
      same = header.every(function(h,i){ return vals[i] === h; });
      if (same) return;

      sheet.clear();
      sheet.getRange(1,1,1,header.length).setValues([header]);
      sheet.setFrozenRows(1);
    } finally {
      lock.releaseLock();
    }
  }
  var keyCol = header.indexOf("DateKey")+1;
  sheet.getRange(2, keyCol, Math.max(1, sheet.getMaxRows()-1)).setNumberFormat("@");
}

function ensureSnapNotesHeader_(sheet) {
  var header = ["Date","SnapshotAt","Note","GeneralNote"];
  var rng = sheet.getRange(1,1,1,header.length);
  var vals = rng.getValues()[0];
  var same = header.every(function(h,i){ return vals[i] === h; });
  if (!same) {
    var lock = LockService.getScriptLock();
    lock.waitLock(LOCK_TIMEOUT);
    try {
      vals = sheet.getRange(1,1,1,header.length).getValues()[0];
      same = header.every(function(h,i){ return vals[i] === h; });
      if (same) return;

      sheet.clear();
      sheet.getRange(1,1,1,header.length).setValues([header]);
      sheet.setFrozenRows(1);
    } finally {
      lock.releaseLock();
    }
  }
}

function ensureSnapHeader_(sheet) {
  var expectedHeader = ["Data","SnapshotAt","Hora","Cirurgiao","Procedimento","DuracaoMin","Sala","Equipamento","Atendimento","Observacao"];
  var currentHeader = [];
  if (sheet.getLastRow() >= 1) {
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  }

  // Se está vazio, simplesmente cria
  if (currentHeader.length === 0) {
    sheet.getRange(1,1,1,expectedHeader.length).setValues([expectedHeader]);
    sheet.setFrozenRows(1);
    return;
  }

  // Verifica se está 100% correto
  if (currentHeader.length === expectedHeader.length) {
    var same = expectedHeader.every(function(h, i){ return currentHeader[i] === h; });
    if (same) return; // Já está perfeito
  }

  // Se chegou aqui, o header está incorreto. Força a recriação completa.
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    // Re-valida (pode ter sido corrigido por outro processo)
    currentHeader = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    if (currentHeader.length === expectedHeader.length) {
      var same = expectedHeader.every(function(h, i){ return currentHeader[i] === h; });
      if (same) return;
    }

    // Limpa e recria o header
    sheet.clearContents();
    sheet.getRange(1,1,1,expectedHeader.length).setValues([expectedHeader]);
    sheet.setFrozenRows(1);
    
  } finally {
    lock.releaseLock();
  }
}

function getDayNote(params) {
  try {
    params = params || {};
    var mode = params.mode || 'current';
    var date = params.date;
    if (!date) return { note:"", carriedFrom:null };

    var notes = getNotesSheets_();

    if (mode === 'snapshot') {
      var s = notes.snapNotes.getDataRange().getValues();
      for (var i=1;i<s.length;i++){
        if (toDisplayDate_(s[i][0]) === date) {
          return { note: String(s[i][2] || ""), carriedFrom: null };
        }
      }
      return { note:"", carriedFrom:null };
    }

    var sh = notes.dayNotes;
    var data = sh.getDataRange().getValues();
    if (data.length < 2) return { note:"", carriedFrom:null };

    var h = data[0];
    var col = { Date:0, DateKey:1, Note:2 };
    var targetKey = dateKey_(date);

    // Busca apenas observação específica do dia (SEM carry-forward)
    for (var r=1;r<data.length;r++){
      if (toKeyString_(data[r][col.DateKey]) === targetKey) {
        return { note: String(data[r][col.Note]||""), carriedFrom: null };
      }
    }

    // 🆕 Não faz mais carry-forward - retorna vazio
    return { note: "", carriedFrom: null };

  } catch (e) {
    Logger.log("Erro em getDayNote: " + e.message);
    throw new Error("Falha ao buscar nota: " + e.message);
  }
}

function upsertDayNote(params) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  try {
    params = params || {};
    var date = params.date;
    var note = params.note == null ? "" : String(params.note);
    if (!date) return { updated:0 };

    var notes = getNotesSheets_();
    var sh = notes.dayNotes;
    var data = sh.getDataRange().getValues();
    var targetKey = dateKey_(date);
    var nowStr = Utilities.formatDate(nowInTz_(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");

    var header = data.length > 0 ? data[0] : [];
    var keyCol = 1; // Coluna "DateKey" (índice 1)
    var noteCol = 2; // Coluna "Note" (índice 2)
    var updated = 0;
    var changesMade = false;
    var found = false;

    // 1. Operação em memória
    for (var r = 1; r < data.length; r++){
      if (toKeyString_(data[r][keyCol]) === targetKey) {
        found = true;
        if (data[r][noteCol] !== note) {
          data[r][0] = date; // Data
          data[r][noteCol] = note; // Note
          data[r][3] = nowStr; // UpdatedAt
          changesMade = true;
        }
        updated = 1;
        break;
      }
    }

    // 2. Escrita em lote (se mudou algo)
    if (changesMade) {
      sh.getRange(1, 1, data.length, data[0].length).setValues(data);
    }

    // 3. Se não achou, adiciona
    if (!found) {
      sh.getRange(sh.getLastRow() + 1, 1, 1, 4).setValues([[date, targetKey, note, nowStr]]);
      return { updated: 1, inserted: true };
    }
    
    return { updated: updated };

  } catch (e) {
    Logger.log("Erro em upsertDayNote: " + e.message);
    throw new Error("Falha ao salvar nota: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Retorna as observações gerais (não dependem de data)
 */
function getGeneralNote() {
  try {
    var props = PropertiesService.getScriptProperties();
    var note = props.getProperty('GENERAL_NOTE') || '';
    return { note: note };
  } catch (e) {
    Logger.log("Erro em getGeneralNote: " + e.message);
    return { note: '' };
  }
}

/**
 * Salva as observações gerais
 */
function saveGeneralNote(note) {
  try {
    var props = PropertiesService.getScriptProperties();
    props.setProperty('GENERAL_NOTE', note || '');
    
    logAuditAction_("SAVE_GENERAL_NOTE", {
      noteLength: (note || '').length
    });
    
    return { success: true };
  } catch (e) {
    Logger.log("Erro em saveGeneralNote: " + e.message);
    throw new Error("Falha ao salvar observações gerais: " + e.message);
  }
}

/**
 * Salva o snapshot das notas (Dia e Geral) na aba SNAP_NOTES.
 * [CORRIGIDO] Agora aceita os textos prontos como parâmetro para evitar erros de leitura.
 */
/**
 * Salva o snapshot das notas (Dia e Geral) na aba SNAP_NOTES.
 * [CORRIGIDO] Garante largura correta do cabeçalho para não cortar as notas.
 */
function snapshotDayNote_(snapNotesSheet, dayNotesSheet, ddmmyyyy, generalNoteSnapshot, dayNoteSnapshot) {
  var snapAt = Utilities.formatDate(nowInTz_(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");

  // 1. Resolve a Nota do Dia
  var note = "";
  if (dayNoteSnapshot !== undefined && dayNoteSnapshot !== null) {
    note = String(dayNoteSnapshot);
  } else {
    var dKey = dateKey_(ddmmyyyy);
    var day = dayNotesSheet.getDataRange().getValues();
    if (day.length >= 2) {
      for (var i = 1; i < day.length; i++) {
        if (toKeyString_(day[i][1]) === dKey) { 
          note = String(day[i][2] || "");
          break;
        }
      }
    }
  }

  // 2. Resolve a Nota Geral
  var genNote = "";
  if (generalNoteSnapshot !== undefined && generalNoteSnapshot !== null) {
    genNote = String(generalNoteSnapshot);
  } else {
    try { genNote = PropertiesService.getScriptProperties().getProperty('GENERAL_NOTE') || ""; } catch(e){}
  }

  // 3. Prepara os dados para salvar
  var s = snapNotesSheet.getDataRange().getValues();
  var dataToKeep = [];
  
  // Cabeçalho Oficial Completo
  var headerPadrao = ["Date", "SnapshotAt", "Note", "GeneralNote"];

  if (s.length > 0) {
    // [CORREÇÃO] Se o cabeçalho existente for menor que o padrão, usa o padrão
    // Isso evita que o setValues corte as últimas colunas
    var currentHeader = s[0];
    if (currentHeader.length < headerPadrao.length) {
       dataToKeep.push(headerPadrao);
    } else {
       dataToKeep.push(currentHeader);
    }

    // Filtra dados antigos
    for (var r = 1; r < s.length; r++) {
      if (toDisplayDate_(s[r][0]) !== ddmmyyyy) {
        // Garante que linhas antigas tenham tamanho consistente preenchendo com vazio se necessário
        var row = s[r];
        while(row.length < headerPadrao.length) {
            row.push("");
        }
        dataToKeep.push(row);
      }
    }
  } else {
     // Cria cabeçalho se vazio
     dataToKeep.push(headerPadrao);
  }

  // Adiciona a nova linha (garantindo 4 colunas)
  dataToKeep.push([ddmmyyyy, snapAt, note, genNote]);

  // 4. Gravação
  snapNotesSheet.clearContents();
  // [CORREÇÃO] Usa o tamanho exato da linha mais larga (header ou dados)
  // Mas como padronizamos acima, dataToKeep[0].length será sempre >= 4
  if (dataToKeep.length > 0) {
      snapNotesSheet.getRange(1, 1, dataToKeep.length, dataToKeep[0].length).setValues(dataToKeep);
  }
}


/**
 * Gera o HTML da impressão final (Versão Integrada Multi-setor)
 * CORRIGIDO: Passa 'consolidatedLineItems' e 'sectorFooters' corretamente.
 */
function getPrintHtml(params) {
  try {
    params = params || {};
    var mode = params.mode || 'current';
    var date = params.date;
    
    if (!date) throw new Error('Informe a data (dd/MM/yyyy).');

    var db = getOrCreateDb_();

    // 1. Dados Básicos das Cirurgias
    var rowsAll = (mode === 'snapshot') 
      ? getRowsFromSnapshot_(db.snapSheet, date) 
      : getRowsFromDbCurrent_(db.dbSheet, [date]);

    // Aplica overrides de linha (texto digitado na hora)
    if (params.rowOverrides) {
         rowsAll.forEach(function(r) {
             if (r.id && params.rowOverrides[r.id] !== undefined) {
                 r.obs = params.rowOverrides[r.id]; // Injeta a obs digitada no site
             }
         });
    }

    // 2. Busca Dados Consolidados dos Setores
    var consolidatedData = getConsolidatedPrintData_(db.ss, date, rowsAll);

    // 3. Separação de Dados (Engenharia vs CME) e Matriz
    var catalog = getCatalog_({ allowCreate: false });
    var rowsEng = [];
    var rowsCme = [];
    
    // Filtro Blacklist apenas para Engenharia (se desejar manter)
    var blacklist = ["RACK DE VIDEO", "ARCO CIRURGICO", "SCOPIA"];

    rowsAll.forEach(function(r) {
      var eqName = r.eq || "";
      var eqKey = normalizeForKey_(eqName);
      var rec = catalog.map[eqKey];
      var team = rec ? normalizeTeam_(rec.equipe) : "";

      // Se não tiver registro, assume Engenharia se não tiver nada escrito, ou tenta adivinhar
      // Mas aqui vamos confiar no catálogo.
      
      if (team === 'CME') {
         rowsCme.push(r);
      } else {
         // Lógica padrão (Engenharia)
         // Aplica blacklist visual APENAS se necessário, ou manda tudo
         var nameNorm = normalizeTeam_(eqName);
         var isBlacklisted = blacklist.some(function(term){ return nameNorm.indexOf(term) >= 0; });
         if (!isBlacklisted) {
            rowsEng.push(r);
         }
      }
    });

    // 3. Separação de Dados (Engenharia vs CME) e Matriz
    // ... (o código de separação rowsEng/rowsCme continua aqui) ...

    // CORREÇÃO: Matriz de uso APENAS com equipamentos de Engenharia
    var M = buildUsageMatrix_(rowsEng); 
    M = filterUsageMatrixForPrint_(M);
    
    // 4. Renderização dos Blocos HTML
    var compactEquipmentHtml = buildPrintBlocksHtml_(rowsEng, consolidatedData.specialEquipMap);
    var cmeEquipmentHtml = buildPrintBlocksHtml_(rowsCme, consolidatedData.specialEquipMap); 
    var usageHtml = buildUsageHtml_(M, date);
    
    // CORREÇÃO: Rodapé de Déficit APENAS com equipamentos de Engenharia
    var criticalFooterHtml = buildCriticalFooterHtml_(rowsEng);

    // 5. Montagem do Template
    var tpl = HtmlService.createTemplateFromFile('Impressao');
    tpl.title = 'Forecast Integrado — ' + date;
    tpl.date = date;
    tpl.surgeryCount = rowsAll.length; 
    
    var uniqueSurgeries = {};
    rowsAll.forEach(function(r){ uniqueSurgeries[r.data + r.hora + r.cir + r.sala] = true; });
    tpl.uniqueSurgeryCount = Object.keys(uniqueSurgeries).length;

    // Injeta Dados
    tpl.compactEquipmentHtml = compactEquipmentHtml;
    tpl.cmeEquipmentHtml = cmeEquipmentHtml; // <--- Passando o novo HTML
    tpl.usageHtml = usageHtml;
    tpl.criticalFooterHtml = criticalFooterHtml;
    
    // Passa Notas de Rodapé manuais (caso existam, mas agora usamos sectorFooters)
    tpl.dayNoteHtml = ""; 
    tpl.generalNoteHtml = ""; 
    
    // Passa Estruturas Novas
    tpl.alertsList = consolidatedData.alertsList;
    tpl.suppliesList = consolidatedData.suppliesList;
    tpl.cmeList = consolidatedData.cmeList;
    tpl.utiStats = consolidatedData.utiStats;
    
    // AS VARIÁVEIS CRÍTICAS
    tpl.sectorFooters = consolidatedData.sectorFooters; // Rodapés coloridos
    tpl.consolidatedLineItems = consolidatedData.consolidatedLineItems; // Notas das linhas

    return tpl.evaluate().getContent();

  } catch (e) {
    Logger.log("Erro em getPrintHtml: " + e.message);
    throw new Error("Falha ao gerar impressão: " + e.message);
  }
}

/**
 * Agrega dados de todos os setores para o relatório
 * ATUALIZADO: Inclui Criança (Baby) e Material Consignado na lista de Suprimentos.
 */
function getConsolidatedPrintData_(ss, date, rowsAll) {
  var dKey = dateKey_(date);
  var metaSheet = ss.getSheetByName('PATIENTS_META');
  var metaMap = {}; 
  var dailyStats = { utiGeral: 0, utiPed: 0, utiCardio: 0 }; 
  
  var sectorFooters = {
      'AGEND': { title: 'Agendamento', general: '', day: '' },
      'CME':   { title: 'CME / OPME', general: '', day: '' },
      'SUPR':  { title: 'Suprimentos', general: '', day: '' },
      'CC':    { title: 'Centro Cirúrgico', general: '', day: '' },
      'ENGC':  { title: 'Engenharia Clínica', general: '', day: '' }
  };

  if (metaSheet) {
      var data = metaSheet.getDataRange().getValues();
      for (var i = 1; i < data.length; i++) {
          if (String(data[i][1]) === dKey) {
              var surgeryId = String(data[i][2]);
              try { 
                var json = JSON.parse(data[i][3]);
                
                if (surgeryId === 'STATS_SUMMARY') {
                   dailyStats = json;
                } else if (surgeryId.indexOf('FOOTER_') === 0) {
                   var sectorCode = surgeryId.replace('FOOTER_', '');
                   var mapCode = { 'AGENDAMENTO':'AGEND', 'CENTROCIRURGICO':'CC', 'ENGCLINICA':'ENGC', 'SUPRIMENTOS':'SUPR' };
                   var key = mapCode[sectorCode] || sectorCode;
                   if (sectorFooters[key]) {
                       sectorFooters[key].general = json.general || '';
                       sectorFooters[key].day = json.day || '';
                   }
                } else {
                   metaMap[surgeryId] = json; 
                }
              } catch(e){}
          }
      }
  }

  var alertsList = [];   // Capa (Comum/Agendamento)
  var suppliesList = []; // Nova Página (Suprimentos)
  var cmeList = [];
  var consolidatedLineItems = [];
  var processedSurgeries = {};

  var utiStats = { 
    geral: parseInt(dailyStats.utiGeral || 0), 
    ped: parseInt(dailyStats.utiPed || 0), 
    cardio: parseInt(dailyStats.utiCardio || 0), 
    vol8h: 0, vol9h: 0, totalPed: 0,
    volUntil7: 0, volUntil959Filtered: 0 // <--- MODIFICADO
  };

  rowsAll.forEach(function(row) {
      var surgeryRawKey = row.dataKey + "|" + row.hora + "|" + row.sala + "|" + row.cir + "|" + row.paciente;
      var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, surgeryRawKey);
      var surgeryId = digest.map(function(b){ var h=(b&0xFF).toString(16); return h.length===1?'0'+h:h; }).join('');

      var meta = metaMap[surgeryId] || {};
      if (processedSurgeries[surgeryId]) return;
      processedSurgeries[surgeryId] = true;

      var eng   = meta.EngClinica || meta.engenharia || {};
      var supr  = meta.Suprimentos || meta.suprimentos || {};
      var agend = meta.Agendamento || meta.agendamento || {};
      var cme   = meta.CME || meta.cme || {};
      var cc    = meta.CentroCirurgico || meta.cc || {};
      var geral = meta.geral || {}; 

      // 1. Estatísticas CC e Horários
      var parts = row.hora.split(':');
      var h = parseInt(parts[0], 10);
      var m = parseInt(parts[1], 10) || 0;
      
      // Contadores existentes
      if (h < 8) utiStats.vol8h++;
      if (h < 9) utiStats.vol9h++;

      // Novos Contadores Específicos
      if (h < 7) utiStats.volUntil7++;

      // Lógica "Agendamento": Até 09:59 (com exclusão de 07:01-07:05)
      if (h < 10) {
          if (h === 7 && m >= 1 && m <= 5) {
              // Ignora
          } else {
              utiStats.volUntil959Filtered++;
          }
      }
      var idadeStr = calculateAge_(row.dtNasc);
      if (idadeStr.indexOf("meses") > -1 || (idadeStr.indexOf("anos") > -1 && parseInt(idadeStr) < 18)) {
          utiStats.totalPed++;
      }

      // 2. Coleta Alertas COMUNS (Capa)
      var flagsCommon = [];
      var isLatex = geral.isLatex || supr.latex; 
      var isRobotica = geral.isRobotica;
      var isHibrida = geral.isHibrida;
      var isLocacao = geral.isLocacao || supr.isLocacao;

      if (isLatex) flagsCommon.push({type:'danger', text:'LÁTEX'});
      if (isRobotica) flagsCommon.push({type:'robotica', text:'Robótica'});
      if (isHibrida) flagsCommon.push({type:'hibrida', text:'Sala Híbrida'});
      if (isLocacao) flagsCommon.push({type:'warning', text:'Locação'});
      if (geral.isCercar) flagsCommon.push({type:'dark', text:'Cercar Atend.'});
      // Mat. Consignado movido para a lista de suprimentos para detalhamento, 
      // mas mantemos na capa se for crítico (aqui decidi deixar na capa também se quiser)
      
      // Agendamento fica na capa
      if (agend.isFP) flagsCommon.push({type:'warning', text:'Formulário Pendente' + (agend.txtFP ? ' ('+agend.txtFP+')' : '')});
      if (agend.isNotorio) flagsCommon.push({type:'info', text:'Paciente Notório' + (agend.txtNotorio ? ' ('+agend.txtNotorio+')' : '')});

      if (flagsCommon.length > 0) {
          alertsList.push({ hora: row.hora, sala: row.sala, paciente: row.paciente, cirurgiao: row.cir, flags: flagsCommon });
      }

      // 3. Coleta Alertas SUPRIMENTOS (Nova Página)
      var flagsSupr = [];
      
      // Transplante
      if (supr.isTransplante) {
          var orgao = supr.selTransplanteOrgao || "?";
          var papel = supr.selTransplantePapel || "?";
          flagsSupr.push({type: 'transplante', text: "Transplante " + orgao + " (" + papel + ")"});
      }

      // Cardíaca (Destaque Vermelho)
      if (supr.isCardiaca) flagsSupr.push({type:'cardio', text:'CIRURGIA CARDÍACA'});

      // === NOVO: Pediátrico (Carro Baby / Kit Baby) ===
      if (supr.selCriancaTipo) {
          flagsSupr.push({type:'info', text: 'Pediátrico: ' + supr.selCriancaTipo});
      }

      // === NOVO: Material Consignado Pendente (Vem do Geral) ===
      if (geral.isMatConsig) {
          // Usamos 'dark' para destacar bem na lista de suprimentos
          flagsSupr.push({type:'dark', text: 'Mat. Consignado: ' + (geral.txtMatConsig || 'Pendente')});
      }

      if (supr.isLocacao) flagsSupr.push({type:'info', text:'Locação: ' + (supr.txtLocacao || '?')});
      if (supr.isCompra) flagsSupr.push({type:'warning', text:'Compra Direta: ' + (supr.txtCompra || '?')});
      if (supr.isPendente) flagsSupr.push({type:'danger', text:'Material Pendente: ' + (supr.txtPendente || '?')});
      // === NOVO: Pendências de Convênio Detalhadas ===
      if (supr.isPendConv) {
          // Tenta ler o objeto novo (JSON salvo)
          var cData = supr.convenioData || {};
          
          // Define o nome do plano
          var planName = cData.plan === 'Outro' ? (cData.other || 'Outro') : (cData.plan || '');
          
          // Monta a lista de itens formatada
          var details = [];
          if (cData.items && Array.isArray(cData.items)) {
              for (var k = 0; k < cData.items.length; k++) {
                  var it = cData.items[k];
                  if (it.item) {
                      // Formata: "Nome do Material (STATUS)"
                      details.push(it.item + " (" + (it.status || 'ANÁLISE') + ")");
                  }
              }
          }
          
          // Tenta compatibilidade com texto antigo, caso não tenha dados novos
          var textLegacy = supr.txtPendConv || '';
          
          // Monta o texto final que aparecerá no PDF
          var finalText = "Convênio";
          if (planName) finalText += ": " + planName;
          
          if (details.length > 0) {
              finalText += " — Itens: " + details.join(', ');
          } else if (textLegacy) {
              finalText += " (" + textLegacy + ")";
          } else if (!planName) {
              finalText += " (Pendente)";
          }

          // Adiciona a flag amarela (warning) na lista
          flagsSupr.push({type:'warning', text: finalText});
      }
      if (supr.isValidacao) flagsSupr.push({type:'success', text:'Validação: ' + (supr.txtValidacao || '?')});

      // Só adiciona se tiver alguma flag de suprimentos
      if (flagsSupr.length > 0) {
          suppliesList.push({ hora: row.hora, sala: row.sala, paciente: row.paciente, cirurgiao: row.cir, flags: flagsSupr });
      }

      // 4. Coleta CME
      if (cme.checks) {
          var cmeItems = [];
          for (var k in cme.checks) { if (cme.checks[k] === true) cmeItems.push(k); }
          if (cmeItems.length > 0) {
              cmeList.push({ hora: row.hora, sala: row.sala, cirurgiao: row.cir, items: cmeItems });
          }
      }

      // 5. Coleta Notas de Linha
      var lineNotes = [];
      var addNote = function(code, text) {
          if (text && text.trim() !== "") {
              lineNotes.push({ dept: code, text: text });
          }
      };

      // Combina todas as observações da Engenharia em um único bloco de texto (já com escape HTML seguro)
      var engNotesCombined = [];
      if (eng.obsGeral && eng.obsGeral.trim() !== "") engNotesCombined.push(escapeHtml_(eng.obsGeral).replace(/\n/g, '<br>'));
      if (eng.obsLocacao && eng.obsLocacao.trim() !== "") engNotesCombined.push('<strong>Observação:</strong> ' + escapeHtml_(eng.obsLocacao).replace(/\n/g, '<br>'));
      
      // Notas de Pendências da Engenharia Clínica (Mostra apenas se não estiver resolvido)
      if (eng.txtAlteracoes && eng.txtAlteracoes.trim() !== "" && (!eng.statusAlteracoes || eng.statusAlteracoes === '')) {
          engNotesCombined.push('<strong>Alterações:</strong> ' + escapeHtml_(eng.txtAlteracoes).replace(/\n/g, '<br>'));
      }
      if (eng.txtConfirmacoes && eng.txtConfirmacoes.trim() !== "" && (!eng.statusConfirmacoes || eng.statusConfirmacoes === '')) {
          engNotesCombined.push('<strong>Confirmações:</strong> ' + escapeHtml_(eng.txtConfirmacoes).replace(/\n/g, '<br>'));
      }

      if (engNotesCombined.length > 0) {
          addNote('ENGC', engNotesCombined.join('<br>'));
      }

      // Escapa e formata os outros setores de forma segura (pois o Impressao.html usa renderização raw <?!= ?> para permitir quebra de linha)
      if (supr.obsGeral && supr.obsGeral.trim() !== "") addNote('SUPR', escapeHtml_(supr.obsGeral).replace(/\n/g, '<br>'));
      if (cme.obsGeral && cme.obsGeral.trim() !== "") addNote('CME', escapeHtml_(cme.obsGeral).replace(/\n/g, '<br>'));
      if (agend.obsGeral && agend.obsGeral.trim() !== "") addNote('AGEND', escapeHtml_(agend.obsGeral).replace(/\n/g, '<br>'));
      if (cc.obsGeral && cc.obsGeral.trim() !== "") addNote('CC', escapeHtml_(cc.obsGeral).replace(/\n/g, '<br>'));
      
      if (lineNotes.length > 0) {
          consolidatedLineItems.push({
              hora: row.hora,
              sala: row.sala,
              paciente: row.paciente,
              cirurgiao: row.cir,
              notes: lineNotes 
          });
      }
  });

  var sortFn = function(a,b){ return timeToMinutes_(a.hora) - timeToMinutes_(b.hora); };
  alertsList.sort(sortFn);
  suppliesList.sort(sortFn); // Ordena nova lista
  cmeList.sort(sortFn);
  consolidatedLineItems.sort(sortFn);

  return {
      alertsList: alertsList,
      suppliesList: suppliesList, // Nova lista
      cmeList: cmeList,
      sectorFooters: sectorFooters,
      consolidatedLineItems: consolidatedLineItems,
      utiStats: utiStats
  };
}


/**
 * Constrói os blocos de equipamentos (Cards) para o PDF
 * Lógica Visual: Crítico (Vermelho) > Especial (Roxo) > Alerta (Amarelo) > OK (Verde)
 */
function buildPrintBlocksHtml_(rows, specialMap) {
  if (!rows || !rows.length) {
    return '<p style="color:#999;text-align:center;padding:20px;">Nenhum equipamento escalado para este dia.</p>';
  }
  
  specialMap = specialMap || {};

  // 1. Agrupa por equipamento
  var grupos = {};
  rows.forEach(function (r) {
    var eq = (r.eq && String(r.eq).trim()) ? r.eq : "Sem Equipamentos";
    if (!grupos[eq]) {
      grupos[eq] = {
        nome: eq,
        itens: [],
        usos: 0,
        disponivel: typeof r.avail === 'number' ? r.avail : null,
        isSemEquipamento: !r.eq || r.eq.trim() === ""
      };
    }
    grupos[eq].itens.push(r);
    grupos[eq].usos++;
  });

  // 2. Define Status e Classes CSS
  for (var nomeEq in grupos) {
    var g = grupos[nomeEq];
    var isSpecial = specialMap[nomeEq] === true;

    if (g.isSemEquipamento) {
      g.status = 'neutral';
      g.badgeText = 'N/A';
    } else if (g.disponivel !== null) {
      if (g.usos > g.disponivel) {
        g.status = 'critical'; // Vermelho (Prioridade Máxima)
        g.badgeText = 'CRÍTICO';
      } else if (isSpecial) {
        g.status = 'special'; // Roxo (Especial solicitado)
        g.badgeText = 'ESPECIAL';
      } else if (g.usos === g.disponivel) {
        g.status = 'warning'; // Amarelo
        g.badgeText = 'NO LIMITE';
      } else {
        g.status = 'ok'; // Verde
        g.badgeText = 'OK';
      }
    } else {
      g.status = 'neutral';
      g.badgeText = 'LIVRE';
    }
  }

  // 3. Ordenação (Crítico -> Especial -> Alerta -> OK -> Alfabetico)
  var eqNames = Object.keys(grupos)
    .filter(function(name) { return !grupos[name].isSemEquipamento; })
    .sort(function (a, b) {
      var gA = grupos[a], gB = grupos[b];
      var score = function(s) { 
          if(s === 'critical') return 0;
          if(s === 'special') return 1;
          if(s === 'warning') return 2;
          return 3;
      };
      var sA = score(gA.status);
      var sB = score(gB.status);
      
      if (sA !== sB) return sA - sB; 
      return a.localeCompare(b, 'pt-BR');
    });

  if (eqNames.length === 0) return '<p style="color:#999;text-align:center;">Nenhum equipamento.</p>';

  // 4. Gera HTML
  var h = [];
  eqNames.forEach(function (nomeEquip) {
    var g = grupos[nomeEquip];
    
    // Início do Card
    h.push('<div class="equipment-card ' + g.status + '">');
    
    // Cabeçalho do Card
    h.push('<div class="eq-header">');
    h.push('<div class="eq-name">' + escapeHtml_(abbreviateForPrint_(g.nome)) + '</div>');
    
    // Badge de Quantidade
    if (g.disponivel !== null) {
       h.push('<div class="eq-info">' + g.usos + '/' + g.disponivel + '</div>');
    } else {
       h.push('<div class="eq-info">' + g.usos + '</div>');
    }
    h.push('</div>'); // Fim Header

    // Lista de Cirurgias dentro do card
    g.itens.forEach(function(it){
      h.push('<div class="surgery-item">');
      h.push('<span class="surgery-time">' + escapeHtml_(it.hora) + '</span> ');
      h.push('<span class="surgery-doctor">' + escapeHtml_(it.cir) + '</span>');
      // Opcional: mostrar sala se quiser
      // h.push(' <span style="color:#999;font-size:7pt">(' + escapeHtml_(it.sala) + ')</span>');
      h.push('</div>');
    });

    h.push('</div>'); // Fim Card
  });

  return h.join('');
}
// Função auxiliar de peso para ordenação
function getSortScore_(status) {
  switch(status) {
    case 'ok': return 1;
    case 'warning': return 1; // Warning junto com normal
    case 'neutral': return 1;
    case 'special': return 2; // Especial no fim
    case 'critical': return 3; // Crítico por último
    default: return 1;
  }
}
/** Lê as observações de Manutenção do catálogo (equipe filtrada, só ativos e com texto). */
function getEquipNotesForTeam_() {
  var cat = getCatalog_({ allowCreate: false });
  if (!cat || !cat.sheet) return [];

  var data = cat.sheet.getDataRange().getValues();
  var out = [];
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var equipe = String(row[cat.idx.equipe] || '').trim();
    if (normalizeTeam_(equipe) !== TEAM_FILTER_CANON) continue;

    var ativo = parseAtivo_(row[cat.idx.ativo]);
    if (!ativo) continue;

    var obs = String(row[cat.idx.observacao] || '').trim();
    if (!obs) continue;

    var nome = String(row[cat.idx.descricao] || row[cat.idx.descricao_tasy] || '').trim();
    out.push({ equip: nome, observacao: obs });
  }

  out.sort(function (a, b) { return a.equip.localeCompare(b.equip, 'pt-BR', { sensitivity: 'base' }); });
  return out;
}

/** Retorna a lista de nomes exibidos (descricao) de TODOS os equipamentos ATIVOS da equipe filtrada */
/** Retorna a lista de nomes exibidos (descricao) de TODOS os equipamentos ATIVOS da equipe filtrada */
function getActiveEquipNamesForTeam_() {
  var cat = getCatalog_({ allowCreate: false }); // Retorna { map: ... }
  if (!cat || !cat.map) return [];

  var names = [];
  var seenRecs = {}; // Para desduplicar os *objetos* de registro
  var mapValues = [];

  // 1. Obter valores únicos do mapa (pois o 'map' tem chaves tasy/desc)
  for (var key in cat.map) {
    if (cat.map.hasOwnProperty(key)) {
      var rec = cat.map[key];
      // Chave única para o registro (pode haver várias chaves no mapa apontando para o mesmo objeto)
      var recKey = (rec.tasy || '') + '||' + (rec.desc || ''); 
      if (!seenRecs[recKey]) {
        mapValues.push(rec);
        seenRecs[recKey] = true;
      }
    }
  }

  // 2. Filtrar os valores únicos
  for (var r = 0; r < mapValues.length; r++) {
    var rec = mapValues[r];
    
    if (normalizeTeam_(rec.equipe) !== TEAM_FILTER_CANON) continue;
    
    // 'rec.ativo' já é um boolean vindo da construção do 'map' em getCatalog_
    if (!rec.ativo) continue; 

    var nome = String(rec.desc || rec.tasy || '').trim();
    if (!nome) continue;
    names.push(nome);
  }

  // 3. Desduplicar e ordenar os nomes (exatamente como no original)
  var seen = {};
  names = names.filter(function(n){ if (seen[n]) return false; seen[n]=true; return true; })
               .sort(function(a,b){ return a.localeCompare(b, 'pt-BR', { sensitivity:'base' }); });
  return names;
}


/** Constrói a tabela de “Observações dos equipamentos” para a impressão. */
function buildEquipNotesHtml_(items) {
  if (!items || !items.length) {
    return '<p class="muted">Nenhuma observação cadastrada nos equipamentos.</p>';
  }
  var h = [];
  h.push('<table class="notes-table">');
  h.push('<colgroup><col style="width:34%"><col></colgroup>');
  h.push('<thead><tr><th>Equipamento</th><th>Observação</th></tr></thead><tbody>');
  items.forEach(function (it) {
    h.push('<tr><td>' + escapeHtml_(it.equip) + '</td><td>' + escapeHtml_(it.observacao).replace(/\n/g,'<br>') + '</td></tr>');
  });
  h.push('</tbody></table>');
  return h.join('');
}

function getUserInfo() {
  try {
    return {
      email: Session.getActiveUser().getEmail()
    };
  } catch(e) {
    return {
      email: "Usuário não disponível" // Fallback para quando o script é executado em outro contexto
    };
  }
}

/**
 * Retorna os nomes dos equipamentos ativos da equipe para popular o dropdown de análise.
 * Endpoint público.
 */
function getAnalyticsMetadata() {
  try {
    // A função getActiveEquipNamesForTeam_() já existe e é otimizada (usa cache)
    var equipNames = getActiveEquipNamesForTeam_();
    return equipNames;
  } catch (e) {
    Logger.log("Erro em getAnalyticsMetadata: " + e.message);
    throw new Error("Falha ao carregar metadados: " + e.message);
  }
}


/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
/**
 * Busca dados de tendência (Demanda Histórica vs Disponibilidade Atual) para um equipamento.
 * Versão SIMPLIFICADA E CORRIGIDA para resolver gráficos vazios.
 * @param {string} equipmentDisplayName O nome de exibição do equipamento (ex: "Bomba de Infusão").
 * @returns {object} { labels: [...], demand: [...], availability: X }
 */
function getTrendData(equipmentDisplayName) {
  if (!equipmentDisplayName) {
    throw new Error("Nome do equipamento não fornecido.");
  }

  try {
    var db = getOrCreateDb_();
    var catalog = getCatalog_({ allowCreate: false });
    var equipKey = normalizeForKey_(equipmentDisplayName);

    // 1. Encontrar o registro no catálogo
    var rec = catalog.map[equipKey];

    if (!rec) {
      Logger.log("getTrendData: Equipamento '" + equipmentDisplayName + "' não encontrado no catálogo.");
      Logger.log("getTrendData: Chave normalizada: '" + equipKey + "'");
      return { labels: [], demand: [], availability: 0 };
    }

    // 2. Obter Disponibilidade Atual
    var availability = Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0));

    // 3. Construir TODAS as possíveis variações de nome deste equipamento
    var allPossibleNames = {};
    
    // Nome de exibição (desc)
    if (rec.desc) {
      allPossibleNames[normalizeForKey_(rec.desc)] = true;
    }
    
    // Nome TASY (descricao_tasy)
    if (rec.tasy) {
      allPossibleNames[normalizeForKey_(rec.tasy)] = true;
    }
    
    // A chave que o usuário usou
    allPossibleNames[equipKey] = true;

    Logger.log("getTrendData: Buscando nos snapshots por estas chaves: " + JSON.stringify(Object.keys(allPossibleNames)));

    // 4. Buscar nos SNAPSHOTS
    var snapSheet = db.snapSheet;
    var snapData = snapSheet.getDataRange().getValues();
    
    if (snapData.length < 2) {
      Logger.log("getTrendData: Nenhum snapshot encontrado.");
      return { labels: [], demand: [], availability: availability };
    }

    var header = snapData[0];
    var col = {
      Data: header.indexOf("Data"),
      Equipamento: header.indexOf("Equipamento")
    };

    if (col.Data < 0 || col.Equipamento < 0) {
      throw new Error("Colunas 'Data' ou 'Equipamento' não encontradas nos Snapshots.");
    }

    // 5. Contar demanda por data
    var demandByDate = {};
    var totalMatches = 0;

    for (var i = 1; i < snapData.length; i++) {
      var row = snapData[i];
      var equipName = String(row[col.Equipamento] || "");
      var snapEquipKey = normalizeForKey_(equipName);

      if (!snapEquipKey) continue;

      // MATCHING: Verifica se essa chave dos snapshots está no nosso set
      if (allPossibleNames[snapEquipKey]) {
        var date = toDisplayDate_(row[col.Data]);
        if (date) {
          var dKey = dateKey_(date);
          if (!demandByDate[dKey]) {
            demandByDate[dKey] = { date: date, count: 0 };
          }
          demandByDate[dKey].count++;
          totalMatches++;
        }
      }
    }

    Logger.log("getTrendData: Total de matches encontrados nos snapshots: " + totalMatches);

    // 6. Montar a resposta
    var sortedKeys = Object.keys(demandByDate).sort();
    var labels = [];
    var demand = [];

    sortedKeys.forEach(function(dKey) {
      labels.push(demandByDate[dKey].date);
      demand.push(demandByDate[dKey].count);
    });

    Logger.log("getTrendData: Retornando " + labels.length + " pontos de dados.");

    return {
      labels: labels,
      demand: demand,
      availability: availability
    };

  } catch (e) {
    Logger.log("Erro em getTrendData: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha ao buscar dados de tendência: " + e.message);
  }
}




/**
 * FUNÇÃO DE DIAGNÓSTICO - Remove após resolver o problema
 * Verifica o conteúdo dos snapshots para debug
 */
function debugSnapshots() {
  try {
    var db = getOrCreateDb_();
    var snapSheet = db.snapSheet;
    var snapData = snapSheet.getDataRange().getValues();
    
    Logger.log("=== DEBUG SNAPSHOTS ===");
    Logger.log("Total de linhas nos snapshots: " + snapData.length);
    
    if (snapData.length < 2) {
      Logger.log("❌ PROBLEMA: Não há snapshots criados ainda!");
      return { 
        error: "Não há snapshots. Execute 'Fechar dia' primeiro.",
        totalLinhas: snapData.length 
      };
    }
    
    var header = snapData[0];
    Logger.log("Header dos snapshots: " + JSON.stringify(header));
    
    var col = {
      Data: header.indexOf("Data"),
      Equipamento: header.indexOf("Equipamento")
    };
    
    // Conta equipamentos únicos e datas únicas
    var equipamentos = {};
    var datas = {};
    
    for (var i = 1; i < Math.min(snapData.length, 50); i++) { // Primeiras 50 linhas
      var row = snapData[i];
      var eq = String(row[col.Equipamento] || "");
      var dt = toDisplayDate_(row[col.Data]);
      
      if (eq) {
        var eqKey = normalizeForKey_(eq);
        equipamentos[eqKey] = eq; // Guarda original
      }
      if (dt) datas[dt] = true;
    }
    
    Logger.log("Equipamentos únicos encontrados (primeiros 50): " + Object.keys(equipamentos).length);
    Logger.log("Exemplos de equipamentos: " + JSON.stringify(Object.values(equipamentos).slice(0, 10)));
    Logger.log("Datas únicas: " + JSON.stringify(Object.keys(datas)));
    
    return {
      totalLinhas: snapData.length,
      equipamentosUnicos: Object.keys(equipamentos).length,
      exemplosEquipamentos: Object.values(equipamentos).slice(0, 10),
      datas: Object.keys(datas)
    };
    
  } catch (e) {
    Logger.log("Erro em debugSnapshots: " + e.message);
    return { error: e.message };
  }
}


/**
 * FUNÇÃO DE DIAGNÓSTICO 2 - Verifica catálogo
 */
function debugCatalog() {
  try {
    var catalog = getCatalog_({ allowCreate: false });
    
    Logger.log("=== DEBUG CATÁLOGO ===");
    
    if (!catalog || !catalog.map) {
      Logger.log("❌ PROBLEMA: Catálogo vazio ou não encontrado!");
      return { error: "Catálogo não encontrado" };
    }
    
    var equipAtivos = [];
    var seenDescs = {};
    
    // Itera sobre o map pegando apenas registros únicos
    for (var key in catalog.map) {
      if (catalog.map.hasOwnProperty(key)) {
        var rec = catalog.map[key];
        var desc = rec.desc || rec.tasy || "";
        
        // Evita duplicatas (múltiplas chaves apontam para mesmo registro)
        if (!seenDescs[desc] && desc) {
          seenDescs[desc] = true;
          
          if (rec.ativo && normalizeTeam_(rec.equipe) === TEAM_FILTER_CANON) {
            equipAtivos.push({
              tasy: rec.tasy,
              desc: rec.desc,
              quantidade: rec.quantidade,
              manutencao: rec.manutencao,
              disponivel: Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0))
            });
          }
        }
      }
    }
    
    Logger.log("Total de equipamentos ATIVOS da Eng. Clínica: " + equipAtivos.length);
    Logger.log("Exemplos: " + JSON.stringify(equipAtivos.slice(0, 5)));
    
    return {
      totalAtivos: equipAtivos.length,
      exemplos: equipAtivos.slice(0, 10)
    };
    
  } catch (e) {
    Logger.log("Erro em debugCatalog: " + e.message);
    return { error: e.message };
  }
}

/**
 * FUNÇÃO DE DIAGNÓSTICO 3 - Testa matching para um equipamento
 * @param {string} equipName - Nome do equipamento para testar (ex: "Bomba de Infusão")
 */
function debugMatching(equipName) {
  if (!equipName) {
    Logger.log("❌ Informe o nome do equipamento. Ex: debugMatching('Bomba de Infusão')");
    return;
  }
  
  try {
    Logger.log("=== DEBUG MATCHING PARA: " + equipName + " ===");
    
    var catalog = getCatalog_({ allowCreate: false });
    var equipKey = normalizeForKey_(equipName);
    
    Logger.log("1. Chave normalizada: '" + equipKey + "'");
    
    var rec = catalog.map[equipKey];
    
    if (!rec) {
      Logger.log("❌ PROBLEMA: Equipamento não encontrado no catálogo!");
      Logger.log("Tentando buscar por chaves similares...");
      
      // Busca chaves similares
      var similar = [];
      for (var key in catalog.map) {
        if (key.indexOf(equipKey.split(' ')[0]) >= 0) {
          similar.push(key);
        }
      }
      Logger.log("Chaves similares encontradas: " + JSON.stringify(similar.slice(0, 10)));
      return { error: "Equipamento não encontrado", chaveBuscada: equipKey, similares: similar };
    }
    
    Logger.log("2. Registro encontrado no catálogo:");
    Logger.log("   - tasy: " + rec.tasy);
    Logger.log("   - desc: " + rec.desc);
    Logger.log("   - equipe: " + rec.equipe);
    Logger.log("   - ativo: " + rec.ativo);
    
    // Monta as chaves de busca
    var allPossibleNames = {};
    if (rec.desc) allPossibleNames[normalizeForKey_(rec.desc)] = true;
    if (rec.tasy) allPossibleNames[normalizeForKey_(rec.tasy)] = true;
    allPossibleNames[equipKey] = true;
    
    Logger.log("3. Chaves que serão buscadas nos snapshots: " + JSON.stringify(Object.keys(allPossibleNames)));
    
    // Busca nos snapshots
    var db = getOrCreateDb_();
    var snapData = db.snapSheet.getDataRange().getValues();
    var header = snapData[0];
    var colEquip = header.indexOf("Equipamento");
    
    var matches = [];
    for (var i = 1; i < Math.min(snapData.length, 100); i++) {
      var snapEq = String(snapData[i][colEquip] || "");
      var snapKey = normalizeForKey_(snapEq);
      
      if (allPossibleNames[snapKey]) {
        matches.push(snapEq);
      }
    }
    
    Logger.log("4. Matches encontrados nos snapshots (primeiros 100): " + matches.length);
    if (matches.length > 0) {
      Logger.log("   Exemplos: " + JSON.stringify(matches.slice(0, 5)));
    } else {
      Logger.log("   ❌ NENHUM MATCH! Veja alguns nomes dos snapshots:");
      var exemplosSnap = [];
      for (var j = 1; j < Math.min(snapData.length, 20); j++) {
        exemplosSnap.push(snapData[j][colEquip]);
      }
      Logger.log("   " + JSON.stringify(exemplosSnap));
    }
    
    return {
      encontrado: true,
      registro: rec,
      chavesBusca: Object.keys(allPossibleNames),
      matchesEncontrados: matches.length
    };
    
  } catch (e) {
    Logger.log("Erro em debugMatching: " + e.message);
    return { error: e.message };
  }
}

/**
 * Retorna lista de cirurgiões com contagem de cirurgias (ordenado por mais ativo)
 */
function getSurgeonsList() {
  try {
    var db = getOrCreateDb_();
    var snapSheet = db.snapSheet;
    var snapData = snapSheet.getDataRange().getValues();
    
    if (snapData.length < 2) {
      return [];
    }
    
    var header = snapData[0];
    var colCirurgiao = header.indexOf("Cirurgiao");
    
    if (colCirurgiao < 0) {
      throw new Error("Coluna 'Cirurgiao' não encontrada nos Snapshots.");
    }
    
    // Conta ocorrências de cada cirurgião
    var surgeonCounts = {};
    
    for (var i = 1; i < snapData.length; i++) {
      var surgeon = String(snapData[i][colCirurgiao] || "").trim();
      if (!surgeon || surgeon === "") continue;
      
      if (!surgeonCounts[surgeon]) {
        surgeonCounts[surgeon] = 0;
      }
      surgeonCounts[surgeon]++;
    }
    
    // Converte para array e ordena por contagem (decrescente)
    var surgeonList = [];
    for (var name in surgeonCounts) {
      if (surgeonCounts.hasOwnProperty(name)) {
        surgeonList.push({
          name: name,
          count: surgeonCounts[name]
        });
      }
    }
    
    surgeonList.sort(function(a, b) {
      return b.count - a.count; // Decrescente
    });
    
    return surgeonList;
    
  } catch (e) {
    Logger.log("Erro em getSurgeonsList: " + e.message);
    throw new Error("Falha ao carregar cirurgiões: " + e.message);
  }
}

/**
 * Retorna perfil de utilização de um cirurgião específico
 * @param {string} surgeonName - Nome do cirurgião
 * @returns {object} - { summary, ranking }
 */
function getSurgeonProfile(surgeonName) {
  if (!surgeonName) {
    throw new Error("Nome do cirurgião não fornecido.");
  }
  
  try {
    var db = getOrCreateDb_();
    var snapSheet = db.snapSheet;
    var snapData = snapSheet.getDataRange().getValues();
    
    if (snapData.length < 2) {
      return {
        summary: { totalSurgeries: 0, uniqueEquipments: 0, topEquipment: "-" },
        ranking: []
      };
    }
    
    var header = snapData[0];
    var col = {
      Data: header.indexOf("Data"),
      Cirurgiao: header.indexOf("Cirurgiao"),
      Equipamento: header.indexOf("Equipamento")
    };
    
    if (col.Cirurgiao < 0 || col.Equipamento < 0) {
      throw new Error("Colunas necessárias não encontradas nos Snapshots.");
    }
    
    // Filtra linhas do cirurgião e conta equipamentos
    var equipmentCounts = {};
    var equipmentLastUse = {};
    var totalSurgeries = 0;
    
    for (var i = 1; i < snapData.length; i++) {
      var row = snapData[i];
      var surgeon = String(row[col.Cirurgiao] || "").trim();
      
      if (surgeon.toLowerCase() !== surgeonName.toLowerCase()) continue;
      
      var equipment = String(row[col.Equipamento] || "").trim();
      var date = toDisplayDate_(row[col.Data]);
      
      if (!equipment) continue;
      
      totalSurgeries++;
      
      if (!equipmentCounts[equipment]) {
        equipmentCounts[equipment] = 0;
        equipmentLastUse[equipment] = date;
      }
      
      equipmentCounts[equipment]++;
      
      // Atualiza última utilização (se a data for mais recente)
      if (date && dateKey_(date) > dateKey_(equipmentLastUse[equipment])) {
        equipmentLastUse[equipment] = date;
      }
    }
    
    // Converte para array de ranking
    var ranking = [];
    for (var eq in equipmentCounts) {
      if (equipmentCounts.hasOwnProperty(eq)) {
        ranking.push({
          equipment: eq,
          count: equipmentCounts[eq],
          percentage: totalSurgeries > 0 ? ((equipmentCounts[eq] / totalSurgeries) * 100).toFixed(1) : 0,
          lastUse: equipmentLastUse[eq] || "-"
        });
      }
    }
    
    // Ordena por contagem (decrescente)
    ranking.sort(function(a, b) {
      return b.count - a.count;
    });
    
    // Resumo
    var summary = {
      totalSurgeries: totalSurgeries,
      uniqueEquipments: ranking.length,
      topEquipment: ranking.length > 0 ? ranking[0].equipment : "-"
    };
    
    return {
      summary: summary,
      ranking: ranking
    };
    
  } catch (e) {
    Logger.log("Erro em getSurgeonProfile: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha ao buscar perfil do cirurgião: " + e.message);
  }
}


/**
 * Calcula KPIs gerenciais baseados no histórico de snapshots
 * @param {number} days - Número de dias para análise (7, 30, 90)
 * @returns {object} - KPIs calculados
 */
function getDashboardKPIs(days) {
  days = days || 30;
  
  try {
    var db = getOrCreateDb_();
    var snapSheet = db.snapSheet;
    var catalog = getCatalog_({ allowCreate: false });
    
    var snapData = snapSheet.getDataRange().getValues();
    
    if (snapData.length < 2) {
      return {
        occupancyRate: 0,
        criticalDays: 0,
        topEquipment: { name: "-", count: 0 },
        totalSurgeries: 0,
        trend: { labels: [], data: [] },
        top5Critical: []
      };
    }
    
    var header = snapData[0];
    var col = {
      Data: header.indexOf("Data"),
      Equipamento: header.indexOf("Equipamento")
    };
    
    // 1. Filtra últimos N dias
    var today = nowInTz_();
    var cutoffDate = new Date(today.getTime() - (days * 24 * 60 * 60 * 1000));
    var cutoffKey = Utilities.formatDate(cutoffDate, TIMEZONE, "yyyyMMdd");
    
    var filteredRows = [];
    for (var i = 1; i < snapData.length; i++) {
      var row = snapData[i];
      var date = toDisplayDate_(row[col.Data]);
      if (date && dateKey_(date) >= cutoffKey) {
        filteredRows.push(row);
      }
    }
    
    if (filteredRows.length === 0) {
      return {
        occupancyRate: 0,
        criticalDays: 0,
        topEquipment: { name: "-", count: 0 },
        totalSurgeries: 0,
        trend: { labels: [], data: [] },
        top5Critical: []
      };
    }
    
    // 2. Agrupa dados por data
    var byDate = {};
    var equipmentCounts = {};
    var equipmentCriticalDays = {};
    
    filteredRows.forEach(function(row) {
      var date = toDisplayDate_(row[col.Data]);
      var equipment = String(row[col.Equipamento] || "").trim();
      
      if (!date || !equipment) return;
      
      // Agrupa por data
      if (!byDate[date]) byDate[date] = [];
      byDate[date].push(equipment);
      
      // Conta total de usos por equipamento
      if (!equipmentCounts[equipment]) equipmentCounts[equipment] = 0;
      equipmentCounts[equipment]++;
    });
    
    // 3. Calcula Taxa de Ocupação Média e Dias Críticos
    var datesAnalyzed = Object.keys(byDate);
    var totalOccupancy = 0;
    var criticalDays = 0;
    
    datesAnalyzed.forEach(function(date) {
      var equipList = byDate[date];
      
      // Conta usos por equipamento neste dia
      var dayUsage = {};
      equipList.forEach(function(eq) {
        if (!dayUsage[eq]) dayUsage[eq] = 0;
        dayUsage[eq]++;
      });
      
      // Verifica criticidade e calcula ocupação
      var dayHasCritical = false;
      var dayOccupancySum = 0;
      var dayEquipmentCount = 0;
      
      for (var eq in dayUsage) {
        if (dayUsage.hasOwnProperty(eq)) {
          var eqKey = normalizeForKey_(eq);
          var rec = catalog.map[eqKey];
          
          if (rec && rec.ativo) {
            var available = Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0));
            if (available > 0) {
              var usage = dayUsage[eq];
              var occupancy = (usage / available) * 100;
              dayOccupancySum += occupancy;
              dayEquipmentCount++;
              
              // Verifica se é crítico
              if (usage > available) {
                dayHasCritical = true;
                
                // Registra no histórico de criticidade
                if (!equipmentCriticalDays[eq]) {
                  equipmentCriticalDays[eq] = { days: 0, maxDeficit: 0 };
                }
                equipmentCriticalDays[eq].days++;
                equipmentCriticalDays[eq].maxDeficit = Math.max(
                  equipmentCriticalDays[eq].maxDeficit, 
                  usage - available
                );
              }
            }
          }
        }
      }
      
      if (dayHasCritical) criticalDays++;
      
      if (dayEquipmentCount > 0) {
        totalOccupancy += (dayOccupancySum / dayEquipmentCount);
      }
    });
    
    var avgOccupancy = datesAnalyzed.length > 0 ? (totalOccupancy / datesAnalyzed.length) : 0;
    
    // 4. Equipamento mais usado
    var topEquipment = { name: "-", count: 0 };
    for (var eq in equipmentCounts) {
      if (equipmentCounts.hasOwnProperty(eq)) {
        if (equipmentCounts[eq] > topEquipment.count) {
          topEquipment = { name: eq, count: equipmentCounts[eq] };
        }
      }
    }
    
    // 5. Top 5 equipamentos críticos
    var top5Critical = [];
    for (var eqCrit in equipmentCriticalDays) {
      if (equipmentCriticalDays.hasOwnProperty(eqCrit)) {
        var eqKey2 = normalizeForKey_(eqCrit);
        var rec2 = catalog.map[eqKey2];
        var available2 = rec2 ? Math.max(0, Number(rec2.quantidade || 0) - Number(rec2.manutencao || 0)) : 0;
        
        top5Critical.push({
          equipment: eqCrit,
          criticalDays: equipmentCriticalDays[eqCrit].days,
          maxDeficit: equipmentCriticalDays[eqCrit].maxDeficit,
          currentAvailability: available2
        });
      }
    }
    
    top5Critical.sort(function(a, b) { return b.criticalDays - a.criticalDays; });
    top5Critical = top5Critical.slice(0, 5);
    
    // 6. Tendência (agregação semanal)
    var trendLabels = [];
    var trendData = [];
    datesAnalyzed.sort(function(a, b) { return dateKey_(a).localeCompare(dateKey_(b)); });
    
    // Agrupa em semanas
    var weeklyData = {};
    datesAnalyzed.forEach(function(date) {
      var weekStart = getWeekStart_(date);
      if (!weeklyData[weekStart]) weeklyData[weekStart] = 0;
      weeklyData[weekStart] += byDate[date].length;
    });
    
    var weeks = Object.keys(weeklyData).sort(function(a, b) { 
      return dateKey_(a).localeCompare(dateKey_(b)); 
    });
    
    weeks.forEach(function(week) {
      trendLabels.push(week);
      trendData.push(weeklyData[week]);
    });
    
    return {
      occupancyRate: Math.round(avgOccupancy),
      criticalDays: criticalDays,
      topEquipment: topEquipment,
      totalSurgeries: filteredRows.length,
      trend: { labels: trendLabels, data: trendData },
      top5Critical: top5Critical
    };
    
  } catch (e) {
    Logger.log("Erro em getDashboardKPIs: " + e.message + "\nStack: " + e.stack);
    throw new Error("Falha ao calcular KPIs: " + e.message);
  }
}

/**
 * Retorna a data de início da semana (segunda-feira)
 */
function getWeekStart_(dateStr) {
  var parts = dateStr.match(/^(\d{2})\/(\d{2})\/(\d{4})$/);
  if (!parts) return dateStr;
  
  var d = new Date(parts[3], parts[2] - 1, parts[1]);
  var day = d.getDay();
  var diff = d.getDate() - day + (day === 0 ? -6 : 1); // Ajusta para segunda-feira
  d.setDate(diff);
  
  return Utilities.formatDate(d, TIMEZONE, "dd/MM/yyyy");
}

/**
 * Retorna dados formatados para o Gráfico de Gantt
 * @param {string} date - Data no formato DD/MM/YYYY
 */
function getGanttData(date) {
  try {
    if (!date) throw new Error("Data não informada");
    
    var db = getOrCreateDb_();
    var allData = db.dbSheet.getDataRange().getValues();
    var header = allData[0];
    
    var colIndex = {
        DataKey: header.indexOf("DataKey"),
        Equipamento: header.indexOf("Equipamento"),
        Cirurgiao: header.indexOf("Cirurgiao"),
        Procedimento: header.indexOf("Procedimento"), // Novo
        Sala: header.indexOf("Sala"),                 // Novo
        Hora: header.indexOf("Hora"),
        // CORREÇÃO 1: Nome correto da coluna no DB é DuracaoMin, mas tenta Duracao como fallback
        Duracao: (header.indexOf("DuracaoMin") > -1) ? header.indexOf("DuracaoMin") : header.indexOf("Duracao"), 
        Active: header.indexOf("Active")
      };
    
    var targetKey = dateKey_(date);
    var equipMap = {};
    
    // Busca disponibilidade dos equipamentos
    var catalog = getCatalog_({ allowCreate: false });
    
    // Agrupa cirurgias por equipamento
    for (var i = 1; i < allData.length; i++) {
      var row = allData[i];
      if (toKeyString_(row[colIndex.DataKey]) !== targetKey) continue;
      if (isFalse_(row[colIndex.Active])) continue;
      
      var eq = String(row[colIndex.Equipamento] || "").trim();
      if (!eq) continue;
      
      // CORREÇÃO 2: Usa toDisplayTime_ para converter Objetos de Data em string "HH:mm"
      var hora = toDisplayTime_(row[colIndex.Hora]);
      
      // CORREÇÃO 3: Garante leitura numérica da duração
      var duracao = parseFloat(row[colIndex.Duracao]);
      if (isNaN(duracao) || duracao <= 0) duracao = 60; // Fallback padrão
      
      var cirurgiao = String(row[colIndex.Cirurgiao] || "").trim();
      var sala = String(row[colIndex.Sala] || "").trim();
      var proc = String(row[colIndex.Procedimento] || "").trim();
      
      if (!equipMap[eq]) {
        var key = normalizeForKey_(eq);
        var rec = catalog.map[key];
        var avail = null;
        
        if (rec) {
           avail = Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0));
        }

        equipMap[eq] = {
          name: eq,
          available: avail,
          surgeries: []
        };
      }
      
      equipMap[eq].surgeries.push({
        time: hora,
        duration: duracao,
        surgeon: cirurgiao,
        room: sala,
        proc: proc
      });
    }
    
    // Calcula status e timeline para cada equipamento
    var result = [];
    for (var eqName in equipMap) {
      var eq = equipMap[eqName];
      var timeline = buildGanttTimeline_(eq.surgeries, eq.available);
      
      result.push({
        equipment: eq.name,
        available: eq.available,
        status: timeline.status,
        peakUsage: timeline.peakUsage,
        timeline: timeline.events
      });
    }
    
    // Ordena: críticos primeiro, depois alertas, depois ok
    result.sort(function(a, b) {
      var order = { critical: 0, warning: 1, ok: 2, unknown: 3 };
      var orderA = order[a.status] || 3;
      var orderB = order[b.status] || 3;
      if (orderA !== orderB) return orderA - orderB;
      return a.equipment.localeCompare(b.equipment, 'pt-BR');
    });
    
    return result;
    
  } catch (e) {
    Logger.log("Erro em getGanttData: " + e.message);
    throw new Error("Falha ao gerar dados do Gantt: " + e.message);
  }
}

/**
 * Constrói a timeline de eventos para o Gantt
 */
function buildGanttTimeline_(surgeries, availableCount) {
  var TURNAROUND = 30; // Tempo de remanejamento em minutos
  var events = [];
  
  surgeries.forEach(function(surgery) {
    var startMin = timeToMinutes_(surgery.time);
    var endMin = startMin + surgery.duration;
    var turnEnd = endMin + TURNAROUND;
    
    events.push({
      type: 'surgery',
      startMin: startMin,
      endMin: endMin,
      startTime: surgery.time,
      endTime: minutesToTime_(endMin),
      surgeon: surgery.surgeon,
      room: surgery.room,  // Novo
      proc: surgery.proc,  // Novo
      duration: surgery.duration
    });
    
    events.push({
      type: 'turnaround',
      startMin: endMin,
      endMin: turnEnd,
      startTime: minutesToTime_(endMin),
      endTime: minutesToTime_(turnEnd)
    });
  });
  
  // Calcula pico de uso
  var timeEvents = [];
  events.forEach(function(e) {
    if (e.type === 'surgery') {
      timeEvents.push({ time: e.startMin, delta: 1 });
      timeEvents.push({ time: e.endMin + TURNAROUND, delta: -1 });
    }
  });
  
  timeEvents.sort(function(a, b) {
    if (a.time !== b.time) return a.time - b.time;
    return a.delta > 0 ? 1 : -1;
  });
  
  var currentUsage = 0;
  var peakUsage = 0;
  timeEvents.forEach(function(e) {
    currentUsage += e.delta;
    peakUsage = Math.max(peakUsage, currentUsage);
  });
  
  // Define status
  var status = 'unknown';
  if (availableCount !== null && availableCount > 0) {
    if (peakUsage > availableCount) {
      status = 'critical';
    } else if (peakUsage === availableCount) {
      status = 'warning';
    } else {
      status = 'ok';
    }
  }
  
  return {
    events: events,
    peakUsage: peakUsage,
    status: status
  };
}

/**
 * Converte minutos em horário HH:MM
 */
function minutesToTime_(minutes) {
  var h = Math.floor(minutes / 60);
  var m = minutes % 60;
  return (h < 10 ? '0' : '') + h + ':' + (m < 10 ? '0' : '') + m;
}


/**
 * Registra ação do usuário no log de auditoria
 * @param {string} action - Tipo de ação (ex: "UPLOAD", "SAVE_OBS", "CLOSE_DAY")
 * @param {object} details - Detalhes da ação
 */
/**
 * Registra ação do usuário e LIMPA O CACHE DO DASHBOARD
 */
/**
 * Registra ação do usuário e LIMPA O CACHE V2
 */
function logAuditAction_(action, details) {
  try {
    var db = getOrCreateDb_();
    var ss = db.ss;
    var logSheet = ss.getSheetByName('AUDIT_LOG');
    
    if (!logSheet) {
      logSheet = ss.insertSheet('AUDIT_LOG');
      logSheet.getRange(1, 1, 1, 4).setValues([["Timestamp", "User", "Action", "Details"]]);
      logSheet.setFrozenRows(1);
    }
    
    var user = Session.getActiveUser().getEmail();
    var timestamp = new Date();
    var detailsJson = JSON.stringify(details || {});
    
    logSheet.appendRow([timestamp, user, action, detailsJson]);
    
    // --- MUDANÇA AQUI: Limpa a chave V2 ---
    CacheService.getScriptCache().remove('UPLOAD_DASHBOARD_DATA_V2');
    
  } catch (e) {
    Logger.log("Erro em logAuditAction_: " + e.message);
  }
}

/**
 * Retorna os últimos N registros do log de auditoria
 * @param {number} limit - Quantidade de registros (padrão: 100)
 * @returns {Array} - Lista de logs
 */
/**
 * Retorna os últimos N registros do log de auditoria
 * @param {number} limit - Quantidade de registros (padrão: 100)
 * @returns {Array} - Lista de logs
 */
function getAuditLogs(limit) {
  limit = limit || 100;
  
  Logger.log("getAuditLogs chamado com limit=" + limit);
  
  try {
    var db = getOrCreateDb_();
    Logger.log("DB obtido");
    
    var ss = db.ss;
    Logger.log("Spreadsheet obtido: " + ss.getName());
    
    var logSheet = ss.getSheetByName('AUDIT_LOG');
    Logger.log("LogSheet obtido: " + (logSheet ? "existe" : "null"));
    
    // Se a aba não existe, cria e retorna vazio
    if (!logSheet) {
      Logger.log("Criando aba AUDIT_LOG...");
      logSheet = ss.insertSheet('AUDIT_LOG');
      logSheet.getRange("A1:D1").setValues([["Timestamp", "User", "Action", "Details"]]).setFontWeight("bold");
      logSheet.setFrozenRows(1);
      return [];
    }
    
    var lastRow = logSheet.getLastRow();
    Logger.log("LastRow: " + lastRow);
    
    // Se só tem cabeçalho ou está vazia
    if (lastRow < 2) {
      Logger.log("Aba vazia, retornando array vazio");
      return [];
    }
    
    Logger.log("Lendo dados da planilha...");
    var data = logSheet.getDataRange().getValues();
    Logger.log("Dados lidos: " + data.length + " linhas");
    
    var logs = [];
    var startRow = Math.max(1, data.length - limit);
    Logger.log("StartRow: " + startRow);
    
    // Lê de trás pra frente (mais recentes primeiro)
    for (var i = data.length - 1; i >= startRow; i--) {
      var row = data[i];
      var logObj = {
        timestamp: String(row[0] || ""),
        user: String(row[1] || ""),
        action: String(row[2] || ""),
        details: String(row[3] || "")
      };
      logs.push(logObj);
    }
    
    Logger.log("Total de logs processados: " + logs.length);
    
    if (logs.length > 0) {
      Logger.log("Primeiro log: " + JSON.stringify(logs[0]));
    }
    
    return logs;
    
  } catch (e) {
    Logger.log("❌ ERRO CRÍTICO em getAuditLogs: " + e.message);
    Logger.log("Stack: " + e.stack);
    // IMPORTANTE: Retorna array vazio, NÃO null
    return [];
  }
}


/**
 * Detecta mudanças no catálogo comparando com snapshot anterior
 * @returns {Array} - Lista de mudanças detectadas com prioridade
 */
function detectCatalogChanges() {
  try {
    var catalog = getCatalog_({ allowCreate: false });
    var cache = CacheService.getScriptCache();
    var SNAPSHOT_KEY = 'CATALOG_SNAPSHOT';
    
    // Pega snapshot anterior do cache
    var previousSnapshotJson = cache.get(SNAPSHOT_KEY);
    var previousSnapshot = previousSnapshotJson ? JSON.parse(previousSnapshotJson) : null;
    
    // Monta snapshot atual
    var currentSnapshot = {};
    var seenEquipments = {};
    
    for (var key in catalog.map) {
      if (catalog.map.hasOwnProperty(key)) {
        var rec = catalog.map[key];
        var equipName = rec.desc || rec.tasy || "";
        
        // Evita duplicatas (múltiplas chaves apontam para mesmo equipamento)
        if (!equipName || seenEquipments[equipName]) continue;
        seenEquipments[equipName] = true;
        
        // Só monitora equipamentos ativos da equipe filtrada
        if (!rec.ativo || normalizeTeam_(rec.equipe) !== TEAM_FILTER_CANON) continue;
        
        currentSnapshot[equipName] = {
          quantidade: Number(rec.quantidade || 0),
          manutencao: Number(rec.manutencao || 0),
          disponivel: Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0))
        };
      }
    }
    
    // Se não há snapshot anterior, salva o atual e retorna vazio
    if (!previousSnapshot) {
      cache.put(SNAPSHOT_KEY, JSON.stringify(currentSnapshot), 21600); // 6 horas
      return [];
    }
    
    // Detecta mudanças
    var changes = [];
    
    for (var equipName in currentSnapshot) {
      if (currentSnapshot.hasOwnProperty(equipName)) {
        var current = currentSnapshot[equipName];
        var previous = previousSnapshot[equipName];
        
        if (!previous) {
          // Equipamento novo (não alerta)
          continue;
        }
        
        // Calcula frequência de uso (últimos 30 dias)
        var usageFrequency = calculateUsageFrequency_(equipName, 30);
        var priority = getPriorityLevel_(usageFrequency);
        
        // Detecta tipos de mudança
        var changeType = null;
        var message = "";
        var icon = "";
        
        // 1. Equipamento entrou em manutenção
        if (current.manutencao > previous.manutencao) {
          var diff = current.manutencao - previous.manutencao;
          changeType = "MAINTENANCE_INCREASED";
          icon = "🔧";
          message = diff + (diff === 1 ? " unidade entrou" : " unidades entraram") + " em manutenção";
          
          // Se ficou sem disponibilidade, aumenta prioridade
          if (current.disponivel === 0 && usageFrequency > 0) {
            priority = "CRITICAL";
            icon = "🚨";
            message += " - SEM DISPONIBILIDADE!";
          }
        }
        
        // 2. Equipamento liberado da manutenção
        else if (current.manutencao < previous.manutencao) {
          var diff = previous.manutencao - current.manutencao;
          changeType = "MAINTENANCE_DECREASED";
          icon = "✅";
          message = diff + (diff === 1 ? " unidade liberada" : " unidades liberadas") + " da manutenção";
        }
        
        // 3. Quantidade total aumentou (compra)
        else if (current.quantidade > previous.quantidade) {
          var diff = current.quantidade - previous.quantidade;
          changeType = "QUANTITY_INCREASED";
          icon = "📦";
          message = diff + (diff === 1 ? " unidade adicionada" : " unidades adicionadas") + " ao estoque";
        }
        
        // 4. Quantidade total diminuiu (baixa)
        else if (current.quantidade < previous.quantidade) {
          var diff = previous.quantidade - current.quantidade;
          changeType = "QUANTITY_DECREASED";
          icon = "📉";
          message = diff + (diff === 1 ? " unidade removida" : " unidades removidas") + " do estoque";
          
          // Se ficou sem disponibilidade, aumenta prioridade
          if (current.disponivel === 0 && usageFrequency > 0) {
            priority = "CRITICAL";
            icon = "🚨";
            message += " - SEM DISPONIBILIDADE!";
          }
        }
        
        // Registra mudança
        if (changeType) {
          changes.push({
            equipment: equipName,
            type: changeType,
            icon: icon,
            message: message,
            priority: priority,
            usageFrequency: usageFrequency,
            previous: previous,
            current: current,
            timestamp: Utilities.formatDate(nowInTz_(), TIMEZONE, "yyyy-MM-dd HH:mm:ss")
          });
        }
      }
    }
    
    // Salva snapshot atual
    cache.put(SNAPSHOT_KEY, JSON.stringify(currentSnapshot), 21600); // 6 horas
    
    // Ordena por prioridade (CRITICAL > ATTENTION > INFO)
    var priorityOrder = { CRITICAL: 0, ATTENTION: 1, INFO: 2 };
    changes.sort(function(a, b) {
      return priorityOrder[a.priority] - priorityOrder[b.priority];
    });
    
    return changes;
    
  } catch (e) {
    Logger.log("Erro em detectCatalogChanges: " + e.message);
    return [];
  }
}

/**
 * Calcula frequência de uso de um equipamento (usos por semana)
 * @param {string} equipmentName - Nome do equipamento
 * @param {number} days - Período de análise
 * @returns {number} - Média de usos por semana
 */
function calculateUsageFrequency_(equipmentName, days) {
  try {
    var db = getOrCreateDb_();
    var snapSheet = db.snapSheet;
    var snapData = snapSheet.getDataRange().getValues();
    
    if (snapData.length < 2) return 0;
    
    var header = snapData[0];
    var col = {
      Data: header.indexOf("Data"),
      Equipamento: header.indexOf("Equipamento")
    };
    
    var eqKey = normalizeForKey_(equipmentName);
    
    // Filtra últimos N dias
    var cutoffDate = new Date(nowInTz_().getTime() - (days * 24 * 60 * 60 * 1000));
    var cutoffKey = Utilities.formatDate(cutoffDate, TIMEZONE, "yyyyMMdd");
    
    var count = 0;
    
    for (var i = 1; i < snapData.length; i++) {
      var row = snapData[i];
      var date = toDisplayDate_(row[col.Data]);
      var equipment = String(row[col.Equipamento] || "").trim();
      var snapKey = normalizeForKey_(equipment);
      
      if (snapKey === eqKey && date && dateKey_(date) >= cutoffKey) {
        count++;
      }
    }
    
    // Retorna média por semana
    var weeks = days / 7;
    return weeks > 0 ? Math.round(count / weeks) : 0;
    
  } catch (e) {
    Logger.log("Erro em calculateUsageFrequency_: " + e.message);
    return 0;
  }
}

/**
 * Define nível de prioridade baseado na frequência de uso
 * @param {number} usageFrequency - Usos por semana
 * @returns {string} - CRITICAL | ATTENTION | INFO
 */
function getPriorityLevel_(usageFrequency) {
  if (usageFrequency >= 10) return "CRITICAL";
  if (usageFrequency >= 5) return "ATTENTION";
  return "INFO";
}

/**
 * Marca todas as notificações como lidas
 */
function markNotificationsAsRead() {
  try {
    var cache = CacheService.getScriptCache();
    cache.remove('CATALOG_SNAPSHOT');
    return { success: true };
  } catch (e) {
    Logger.log("Erro em markNotificationsAsRead: " + e.message);
    return { success: false };
  }
}


/**
 * Busca a lista de destinatários de email na aba 'LISTA_EMAILS'.
 * Usa cache para performance (Princípio 1).
 * @returns {Array<string>} Lista de endereços de email ativos.
 */
/**
 * Busca a lista de destinatários de email na aba 'LISTA_EMAILS'.
 * Usa cache para performance (Princípio 1).
 * @returns {Array<string>} Lista de endereços de email ativos.
 */
/**
 * Busca a lista de destinatários de email na aba 'LISTA_EMAILS'.
 * Usa cache para performance (Princípio 1).
 * @returns {Array<string>} Lista de endereços de email ativos.
 */
function getEmailRecipients_() {
  var cache = CacheService.getScriptCache();
  var CACHE_KEY = 'EMAIL_RECIPIENTS';
  cache.remove(CACHE_KEY); // FORÇA A LIMPEZA DO CACHE
  Logger.log("DEBUG: Cache da lista de emails limpo.");

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName('LISTA_EMAILS');
  
  if (!sheet) {
    Logger.log("DEBUG: A aba 'LISTA_EMAILS' não foi encontrada.");
    // (O restante da lógica de criação da aba...)
    Logger.log("Aba 'LISTA_EMAILS' não encontrada. Criando...");
    sheet = ss.insertSheet('LISTA_EMAILS');
    sheet.getRange("A1:C1").setValues([["Usuário", "Email", "Ativo"]]).setFontWeight("bold");
    sheet.getRange("A2:C2").setValues([["Nome Exemplo", "exemplo@email.com", "TRUE"]]);
    sheet.setFrozenRows(1);
    sheet.setColumnWidth(1, 200);
    sheet.setColumnWidth(2, 300);
    sheet.setColumnWidth(3, 80);
    return []; // Retorna vazio pois acabou de criar
  }

  var data = sheet.getDataRange().getValues();
  if (data.length < 2) {
    Logger.log("DEBUG: A aba 'LISTA_EMAILS' está vazia (só tem cabeçalho ou está vazia).");
    return [];
  }

  var header = data[0];
  Logger.log("DEBUG: Cabeçalho encontrado: " + JSON.stringify(header));
  
  var col = {
    Usuario: header.indexOf("Usuário"),
    Email: header.indexOf("Email"),
    Ativo: header.indexOf("Ativo")
  };
  
  Logger.log("DEBUG: Índices das colunas: Email=" + col.Email + ", Ativo=" + col.Ativo);

  if (col.Email < 0 || col.Ativo < 0) {
    Logger.log("DEBUG: ERRO CRÍTICO - Colunas 'Email' ou 'Ativo' não encontradas. Verifique os nomes no cabeçalho (Linha 1).");
    return [];
  }

  var recipients = [];
  Logger.log("DEBUG: Verificando " + (data.length - 1) + " linhas de dados...");

  for (var i = 1; i < data.length; i++) {
    var email = String(data[i][col.Email] || "").trim();
    var ativoRaw = data[i][col.Ativo]; // Valor bruto (pode ser true, false, "TRUE", "FALSE", "")
    var ativo = isTrue_(ativoRaw);
    
    // Log detalhado de cada linha
    Logger.log("DEBUG: Lendo Linha " + (i + 1) + ": Email='" + email + "', Valor 'Ativo' (bruto)='" + ativoRaw + "', 'Ativo' (processado)="+ativo);

    if (email && email.indexOf('@') > 0 && ativo) {
      recipients.push(email);
      Logger.log("DEBUG: --- SUCESSO: Linha " + (i + 1) + " adicionada à lista.");
    } else if (!ativo) {
      Logger.log("DEBUG: --- IGNORADO: Linha " + (i + 1) + " (Ativo está desmarcado ou 'FALSE').");
    } else {
      Logger.log("DEBUG: --- IGNORADO: Linha " + (i + 1) + " (Email inválido ou vazio).");
    }
  }
  
  if (recipients.length === 0) {
    Logger.log("DEBUG: Nenhum destinatário ativo foi encontrado após verificar todas as linhas.");
  } else {
    Logger.log("DEBUG: Lista final de destinatários: " + recipients.join(", "));
  }

  // Não vamos usar o cache durante o diagnóstico
  // cache.put(CACHE_KEY, JSON.stringify(recipients), 600);
  return recipients;
}
/**
 * Gera e envia o PDF do forecast para a lista de emails.
 * @param {string} ddmmyyyy A data (dd/MM/yyyy) do forecast a ser enviado.
 */
/**
 * Gera e envia o PDF.
 * ACEITA overrides para passar ao getPrintHtml.
 */
/**
 * Gera e envia o PDF.
 * ACEITA overrides para passar ao getPrintHtml (Notas e Linhas Específicas).
 */
function sendForecastPdf_(ddmmyyyy, overrides) {
  try {
    overrides = overrides || {};
    var recipients = getEmailRecipients_();
    
    if (!recipients || recipients.length === 0) {
      Logger.log("Abortando PDF: Sem destinatários.");
      return;
    }

    var logoFileId = "1CKzoB8kPcpwQ2f8X8w-NXpU2Dzd9x76C";
    var logoBase64 = null;
    try {
      var logoFile = DriveApp.getFileById(logoFileId);
      var logoBlob = logoFile.getBlob();
      logoBase64 = 'data:' + logoBlob.getContentType() + ';base64,' + Utilities.base64Encode(logoBlob.getBytes());
    } catch (e) {}

    // Gera HTML (PASSANDO TODOS OS OVERRIDES)
    var printParams = {
      mode: 'current',
      date: ddmmyyyy,
      expanded: [],
      dayNoteOverride: overrides.dayNote, 
      generalNoteOverride: overrides.generalNote,
      rowOverrides: overrides.rowObs // <--- Passa o mapa de observações das linhas
    };

    var htmlContent = getPrintHtml(printParams);
    
    if (logoBase64) {
      htmlContent = htmlContent.replace(/https:\/\/lh3\.googleusercontent\.com\/d\/[^"]+/g, logoBase64);
    }

    var pdfFileName = 'Forecast_EngClinica_' + dateKey_(ddmmyyyy) + '.pdf';
    var pdfBlob = Utilities.newBlob(htmlContent, 'text/html', pdfFileName).getAs('application/pdf');
    pdfBlob.setName(pdfFileName);

    var subject = "Forecast Engenharia Clínica - " + ddmmyyyy;
    var htmlBody = "Olá,<br><br>Segue em anexo o forecast para o dia <strong>" + ddmmyyyy + "</strong>.<br><br>Este é um e-mail automático.<br>";
    var currentUser = Session.getActiveUser().getEmail();

    MailApp.sendEmail({
      to: currentUser,
      bcc: recipients.join(","),
      subject: subject,
      htmlBody: htmlBody,
      attachments: [pdfBlob]
    });

  } catch (e) {
    Logger.log("Falha no email do forecast: " + e.message);
  }
}



/**
 * NOVA LÓGICA DE SIMULAÇÃO (FASE 3)
 * Calcula o pico de uso de um equipamento baseado na duração e remanejamento.
 * @param {Array<Object>} items - Lista de cirurgias (com .hora e .dur).
 * @param {number} availableCount - Quantidade disponível de equipamentos.
 * @returns {Object} - { status, icon, statusText, peakUsage }
 */
function calculateTimelineStatus_(items, availableCount, isSemEquipamento) {
  var TURNAROUND_TIME = 30; 
  if (isSemEquipamento) return { status: 'sem-equipamento', icon: '📋', statusText: 'SEM EQUIPAMENTOS', peakUsage: 0 };
  if (availableCount === null || availableCount === 0) {
    if (items.length > 0 && availableCount === 0) return { status: 'critico', icon: '🔴', statusText: 'CRÍTICO', peakUsage: items.length };
    return { status: 'unknown', icon: '⚪', statusText: 'N/A', peakUsage: 0 };
  }

  // Simulação simplificada de pico
  var events = [];
  items.forEach(function(it) {
    // timeToMinutes_ deve existir no código (função utilitária)
    var start = 0; 
    try { start = timeToMinutes_(it.hora); } catch(e){}
    var dur = it.dur || 60;
    events.push({ t: start, type: 1 });
    events.push({ t: start + dur + TURNAROUND_TIME, type: -1 });
  });
  
  events.sort(function(a,b){ return a.t - b.t || a.type - b.type; }); // type -1 (fim) antes de 1 (inicio)
  
  var max = 0, curr = 0;
  events.forEach(function(e){ curr += e.type; max = Math.max(max, curr); });

  if (max > availableCount) return { status: 'critico', icon: '🔴', statusText: 'CRÍTICO', peakUsage: max };
  if (max === availableCount) return { status: 'alerta', icon: '⚠️', statusText: 'ALERTA', peakUsage: max };
  return { status: 'ok', icon: '🟢', statusText: 'OK', peakUsage: max };
}

/**
 * Cria ou recupera a aba do banco de tempos.
 */
function getOrCreateDurationDb_() {
  var ss = getOrCreateDb_().ss; // Reutiliza a planilha 'ForecastDB'
  var sheet = ss.getSheetByName(DURATION_SHEET_NAME);
  if (!sheet) {
    sheet = ss.insertSheet(DURATION_SHEET_NAME);
    sheet.getRange("A1:C1").setValues([["ProcKey", "Procedimento", "DuracaoMin"]]).setFontWeight("bold");
    sheet.setFrozenRows(1);
  }
  return sheet;
}


/**
 * Lê o banco de tempos e retorna um mapa para lookup rápido.
 * Usa Cache (Princípio 1).
 * @returns {Object} Mapa no formato { procKey: duracaoMin }
 */
function getDurationMap_() {
  var cache = CacheService.getScriptCache();
  var CACHE_KEY = 'DURATION_MAP';
  var cached = cache.get(CACHE_KEY);
  if (cached) {
    return JSON.parse(cached);
  }

  var sheet = getOrCreateDurationDb_();
  var data = sheet.getDataRange().getValues();
  var map = {};
  
  if (data.length < 2) return map;

  var colKey = 0; // ProcKey
  var colMin = 2; // DuracaoMin

  for (var i = 1; i < data.length; i++) {
    var key = data[i][colKey];
    var min = parseInt(data[i][colMin], 10);
    if (key && min > 0) {
      map[key] = min;
    }
  }
  
  cache.put(CACHE_KEY, JSON.stringify(map), 600); // Cache 10 min
  return map;
}


/**
 * Execute esta função manualmente pelo editor para destravar o sistema
 * caso o cache esteja corrompido.
 */
function debugResetCache() {
  var cache = CacheService.getScriptCache();
  cache.remove('ACTIVE_DATES_LIST');
  cache.remove('CATALOG_MAP');
  cache.remove('CATALOG_SNAPSHOT');
  Logger.log("Todos os caches foram limpos. Tente recarregar a página agora.");
}
function testSurgeryCount() {
  var db = getOrCreateDb_();
  var rows = getRowsFromDbCurrent_(db.dbSheet, []);
  var result = buildHtml_(rows, { editable: true });
  
  Logger.log("=== TESTE DE CONTAGEM ===");
  Logger.log("Cirurgias: " + result.surgeryCount);
  Logger.log("Equipamentos: " + result.equipCount);
  Logger.log("Registros: " + result.rowCount);
  
  return result;
}


function testGetAuditLogs() {
  try {
    Logger.log("=== TESTE GET AUDIT LOGS ===");
    
    var result = getAuditLogs(200);
    
    Logger.log("Tipo do resultado: " + typeof result);
    Logger.log("Resultado é null? " + (result === null));
    Logger.log("Resultado é array? " + Array.isArray(result));
    
    if (result) {
      Logger.log("Quantidade de logs: " + result.length);
      if (result.length > 0) {
        Logger.log("Primeiro log: " + JSON.stringify(result[0]));
      }
    } else {
      Logger.log("❌ RESULTADO É NULL OU UNDEFINED!");
    }
    
    return result;
    
  } catch (e) {
    Logger.log("❌ ERRO NO TESTE: " + e.message);
    Logger.log("Stack: " + e.stack);
    return null;
  }
}



function debugPrintBlocks() {
  try {
    var db = getOrCreateDb_();
    
    // Primeiro, vamos ver quais datas existem
    var dates = getActiveDates_(db.dbSheet);
    Logger.log("=== DATAS DISPONÍVEIS ===");
    Logger.log(dates.join(", "));
    
    if (dates.length === 0) {
      Logger.log("ERRO: Não há datas ativas no sistema!");
      return;
    }
    
    var date = dates[dates.length - 1]; // Pega a última data
    Logger.log("\n=== TESTANDO COM DATA: " + date + " ===");
    
    var rows = getRowsFromDbCurrent_(db.dbSheet, [date]);
    Logger.log("Total de linhas: " + rows.length);
    
    if (rows.length === 0) {
      Logger.log("ERRO: Nenhuma linha retornada para esta data!");
      return;
    }
    
    // Mostra alguns registros
    for (var i = 0; i < Math.min(3, rows.length); i++) {
      var r = rows[i];
      Logger.log("\nLinha " + (i+1) + ":");
      Logger.log("  r.eq: '" + r.eq + "' (tipo: " + typeof r.eq + ", vazio? " + (r.eq === "" || !r.eq) + ")");
      Logger.log("  r.cir: '" + r.cir + "'");
    }
    
    // Agora testa o HTML gerado
    Logger.log("\n=== TESTANDO buildPrintBlocksHtml_ ===");
    var html = buildPrintBlocksHtml_(rows);
    
    // Procura por "Sem Equipamentos" no HTML
    var semEquipIndex = html.indexOf("Sem Equipamentos");
    if (semEquipIndex > -1) {
      var trecho = html.substring(Math.max(0, semEquipIndex - 100), semEquipIndex + 100);
      Logger.log("Trecho do HTML ao redor de 'Sem Equipamentos':");
      Logger.log(trecho);
    }
    
    // Procura por "undefined"
    var undefinedIndex = html.indexOf("undefined");
    if (undefinedIndex > -1) {
      var trecho2 = html.substring(Math.max(0, undefinedIndex - 100), undefinedIndex + 100);
      Logger.log("\n⚠️ ENCONTRADO 'undefined' no HTML!");
      Logger.log("Trecho:");
      Logger.log(trecho2);
    } else {
      Logger.log("\n✅ Nenhum 'undefined' encontrado no HTML gerado!");
    }
    
    return { dates: dates, testDate: date, rowCount: rows.length };
    
  } catch (e) {
    Logger.log("Erro: " + e.message);
    Logger.log("Stack: " + e.stack);
    return null;
  }
}


// =================================================================
// FUNÇÕES EXCLUSIVAS PARA IMPRESSÃO (PDF) - SEM AFETAR O SITE
// =================================================================

/** * Busca dados para a página 2 do PDF (Inventário Completo).
 * Diferente da função do site, esta traz Qtd, Manut e Disponível.
 */
function getInventoryForPrint_() {
  var cat = getCatalog_({ allowCreate: false });
  if (!cat || !cat.sheet) return [];

  var data = cat.sheet.getDataRange().getValues();
  var out = [];
  
  for (var r = 1; r < data.length; r++) {
    var row = data[r];
    var equipe = String(row[cat.idx.equipe] || '').trim();
    
    // Filtra apenas Engenharia Clínica e Ativos
    if (normalizeTeam_(equipe) !== TEAM_FILTER_CANON) continue;
    if (!parseAtivo_(row[cat.idx.ativo])) continue;

    var nome = String(row[cat.idx.descricao] || row[cat.idx.descricao_tasy] || '').trim();
    var obs = String(row[cat.idx.observacao] || '').trim();
    var qtd = Number(row[cat.idx.quantidade] || 0);
    var manut = Number(row[cat.idx.manutencao] || 0);
    var disp = Math.max(0, qtd - manut);

    out.push({ 
      equip: nome, 
      observacao: obs,
      qtd: qtd,
      manut: manut,
      disp: disp
    });
  }

  // Ordenação para o PDF: Quem tem OBS primeiro, depois alfabético
  out.sort(function (a, b) {
    var hasObsA = (a.observacao !== "");
    var hasObsB = (b.observacao !== "");
    if (hasObsA && !hasObsB) return -1; 
    if (!hasObsA && hasObsB) return 1;  
    return a.equip.localeCompare(b.equip, 'pt-BR', { sensitivity: 'base' });
  });

  return out;
}

/** * Gera o HTML da tabela da página 2 (Inventário).
 */
function buildInventoryTableForPrint_(items) {
  if (!items || !items.length) return '<p class="muted">Nenhum equipamento.</p>';
  
  var h = [];
  h.push('<table class="equipment-table">');
  h.push('<colgroup>');
  h.push('<col style="width: 35%;">'); // Equipamento
  h.push('<col style="width: 10%;">'); // Qtd
  h.push('<col style="width: 10%;">'); // Disp
  h.push('<col style="width: 10%;">'); // Manut
  h.push('<col style="width: 35%;">'); // Obs
  h.push('</colgroup>');
  
  h.push('<thead><tr>');
  h.push('<th>EQUIPAMENTO</th>');
  h.push('<th class="center">QTD</th>');
  h.push('<th class="center">DISP</th>');
  h.push('<th class="center">MANUT</th>');
  h.push('<th>OBSERVAÇÃO</th>');
  h.push('</tr></thead><tbody>');

  items.forEach(function (it) {
    // Destaca linhas com observação (fundo amarelo claro)
    var rowStyle = it.observacao ? 'background-color: #fff3cd;' : '';
    // Destaca manutenção em vermelho se houver
    var manutStyle = it.manut > 0 ? 'color: red; font-weight: bold;' : '';

    h.push('<tr style="' + rowStyle + '">');
    h.push('<td><strong>' + escapeHtml_(it.equip) + '</strong></td>');
    h.push('<td class="center">' + it.qtd + '</td>');
    h.push('<td class="center">' + it.disp + '</td>');
    h.push('<td class="center" style="' + manutStyle + '">' + it.manut + '</td>');
    h.push('<td>' + escapeHtml_(it.observacao).replace(/\n/g,'<br>') + '</td>');
    h.push('</tr>');
  });
  
  h.push('</tbody></table>');
  return h.join('');
}

/** Filtra equipamentos que TEM observação para exibir no rodapé. */
function getOnlyObservationsForPrint_() {
  var allItems = getInventoryForPrint_(); // Reusa a função que criamos antes
  return allItems.filter(function(it) {
    return it.observacao && it.observacao.trim() !== "";
  });
}

/** Gera HTML simples das observações (Apenas quem tem nota). */
function buildObservationsFooterHtml_(items) {
  if (!items || !items.length) return '';
  
  var h = [];
  h.push('<table class="inventory-table">');
  h.push('<thead><tr>');
  h.push('<th>EQUIPAMENTO</th>');
  h.push('<th class="center" style="width:60px;">QTD</th>');
  h.push('<th class="center" style="width:60px;">DISP.</th>');
  h.push('<th class="center" style="width:60px;">MANUT.</th>');
  h.push('<th>OBSERVAÇÃO</th>');
  h.push('</tr></thead><tbody>');

  items.forEach(function (it) {
    var rowClass = it.observacao ? ' highlight-row' : '';
    h.push('<tr class="' + rowClass + '">');
    h.push('<td><strong>' + escapeHtml_(it.equip) + '</strong></td>');
    h.push('<td class="center">' + it.qtd + '</td>');
    h.push('<td class="center">' + it.disp + '</td>');
    
    if (it.manut > 0) {
      h.push('<td class="center maintenance-alert">' + it.manut + '</td>');
    } else {
      h.push('<td class="center">' + it.manut + '</td>');
    }
    
    h.push('<td>' + escapeHtml_(it.observacao).replace(/\n/g,'<br>') + '</td>');
    h.push('</tr>');
  });
  
  h.push('</tbody></table>');
  return h.join('');
}

/**
 * Classifica um horário em período do dia
 * @param {string} hora - Horário no formato "HH:mm"
 * @returns {string} - 'morning', 'afternoon' ou 'night'
 */
function getPeriodFromTime_(hora) {
  if (!hora) return 'morning';
  var minutes = timeToMinutes_(hora);
  
  if (minutes >= 360 && minutes < 720) return 'morning'; // 06:00 - 11:59
  if (minutes >= 720 && minutes < 1080) return 'afternoon'; // 12:00 - 17:59
  return 'night'; // 18:00 - 05:59
}

/** Remove equipamentos sem uso da matriz para impressão limpa. */
function filterUsageMatrixForPrint_(M) {
  if (!M || !M.equipList) return M;
  
  var newEquipList = [];
  M.equipList.forEach(function(eq){
    // Só mantém se tiver uso > 0
    if (M.rowTotals[eq] > 0) {
      newEquipList.push(eq);
    }
  });
  
  M.equipList = newEquipList;
  return M;
}


/**
 * Gera o rodapé de Alerta para equipamentos com déficit (Uso > Disponível).
 * Formato compacto horizontal por período (Manhã/Tarde/Noite).
 */
function buildCriticalFooterHtml_(rows) {
  if (!rows || !rows.length) return '';

  var periods = {
    morning: { label: 'Manhã (06:00 - 11:59)', icon: '🌅', equipments: {} },
    afternoon: { label: 'Tarde (12:00 - 17:59)', icon: '☀️', equipments: {} },
    night: { label: 'Noite (18:00 - 05:59)', icon: '🌙', equipments: {} }
  };

  rows.forEach(function(r) {
    var eq = (r.eq && String(r.eq).trim()) ? r.eq : null;
    if (!eq) return;

    var period = getPeriodFromTime_(r.hora);
    var avail = typeof r.avail === 'number' ? r.avail : 0;

    if (!periods[period].equipments[eq]) {
      periods[period].equipments[eq] = {
        nome: eq,
        usos: 0,
        disponivel: avail
      };
    }
    periods[period].equipments[eq].usos++;
  });

  var h = [];
  var hasContent = false;

  ['morning', 'afternoon', 'night'].forEach(function(periodKey) {
    var period = periods[periodKey];
    var eqs = period.equipments;
    var equipList = Object.keys(eqs);

    if (equipList.length === 0) return;

    var byStatus = { critico: [], alerta: [], ok: [] };

    equipList.forEach(function(eqName) {
      var eq = eqs[eqName];
      
      if (eq.disponivel === 0) return;
      
      var status;
      if (eq.usos > eq.disponivel) {
        status = 'critico';
      } else if (eq.usos === eq.disponivel) {
        status = 'alerta';
      } else {
        status = 'ok';
      }
      
      byStatus[status].push({ 
        nome: eq.nome, 
        usos: eq.usos, 
        disponivel: eq.disponivel 
      });
    });

    ['critico', 'alerta', 'ok'].forEach(function(s) {
      byStatus[s].sort(function(a, b) { 
        return a.nome.localeCompare(b.nome, 'pt-BR'); 
      });
    });

    h.push('<div class="period-block">');
    h.push('<div class="period-header ' + periodKey + '">');
    h.push('<span>' + period.icon + ' ' + period.label + '</span>');
    h.push('<span>' + equipList.length + ' equipamentos</span>');
    h.push('</div>');
    
    h.push('<div class="period-body">');

    if (byStatus.critico.length > 0) {
      h.push('<div class="status-group">');
      h.push('<div class="status-label critical">🔴 Críticos (' + byStatus.critico.length + ')</div>');
      h.push('<div class="equipment-badges">');
      byStatus.critico.forEach(function(e) {
        var deficit = e.usos - e.disponivel;
        h.push('<span class="eq-badge critical">');
        h.push(escapeHtml_(e.nome));
        h.push(' <span class="usage-info">' + e.usos + '/' + e.disponivel + ' (-' + deficit + ')</span>');
        h.push('</span>');
      });
      h.push('</div></div>');
    }

    if (byStatus.alerta.length > 0) {
      h.push('<div class="status-group">');
      h.push('<div class="status-label warning">⚠️ Alertas (' + byStatus.alerta.length + ')</div>');
      h.push('<div class="equipment-badges">');
      byStatus.alerta.forEach(function(e) {
        h.push('<span class="eq-badge warning">');
        h.push(escapeHtml_(e.nome));
        h.push(' <span class="usage-info">' + e.usos + '/' + e.disponivel + '</span>');
        h.push('</span>');
      });
      h.push('</div></div>');
    }

    if (byStatus.ok.length > 0) {
      h.push('<div class="status-group">');
      h.push('<div class="status-label ok">🟢 OK (' + byStatus.ok.length + ')</div>');
      h.push('<div class="equipment-badges">');
      byStatus.ok.forEach(function(e) {
        h.push('<span class="eq-badge ok">');
        h.push(escapeHtml_(e.nome));
        h.push(' <span class="usage-info">' + e.usos + '/' + e.disponivel + '</span>');
        h.push('</span>');
      });
      h.push('</div></div>');
    }

    h.push('</div></div>');
    hasContent = true;
  });

  return hasContent ? h.join('') : '';
}

/**
 * Constrói o bloco de "Observações Específicas" (comentários da tabela de cirurgias).
 * Formato: Hora - Cirurgião: Observação
 */
function buildSpecificObsHtml_(rows) {
  if (!rows || !rows.length) return "";

  var items = [];
  rows.forEach(function(r) {
    var obs = String(r.obs || "").trim();
    if (obs) {
      items.push({
        hora: r.hora,
        cir: r.cir,
        texto: obs,
        // Ordenação auxiliar (se necessário)
        sortKey: (r.hora || "") + (r.cir || "")
      });
    }
  });

  if (items.length === 0) return "";

  // Ordena por horário
  items.sort(function(a, b) {
    return timeToMinutes_(a.hora) - timeToMinutes_(b.hora);
  });

  var h = [];
  h.push('<ul style="list-style-type: none; padding: 0; margin: 0;">');
  
  items.forEach(function(it) {
    h.push('<li style="margin-bottom: 6px; padding-bottom: 6px; border-bottom: 1px dashed #eee;">');
    h.push('<strong style="color: #0078D4;">' + escapeHtml_(it.hora) + ' - ' + escapeHtml_(it.cir) + ':</strong> ');
    
    // Os itens já vêm formatados do `getConsolidatedPrintData_` com escapeHtml_ e <br> injetado.
    // Assim, podemos renderizá-los diretamente. Se algum item vier sem <br>, as quebras de linha raw não importarão.
    h.push('<span>' + it.texto + '</span>');
    h.push('</li>');
  });
  
  h.push('</ul>');
  return h.join('');
}


/**
 * Classifica um horário em período do dia
 * @param {string} hora - Horário no formato "HH:mm"
 * @returns {string} - 'morning', 'afternoon' ou 'night'
 */
function getPeriodFromTime_(hora) {
  if (!hora) return 'morning';
  var minutes = timeToMinutes_(hora);
  
  if (minutes >= 360 && minutes < 720) return 'morning'; // 06:00 - 11:59
  if (minutes >= 720 && minutes < 1080) return 'afternoon'; // 12:00 - 17:59
  return 'night'; // 18:00 - 05:59
}
function testSurgeryCountWithCache() {
  var cache = CacheService.getScriptCache();
  
  // Lista as chaves de contagem no cache
  Logger.log("=== CONTAGENS ARMAZENADAS NO CACHE ===");
  
  var db = getOrCreateDb_();
  var dates = getActiveDates_(db.dbSheet);
  
  dates.forEach(function(date) {
    var key = 'SURGERY_COUNT_' + dateKey_(date);
    var count = cache.get(key);
    Logger.log(date + ": " + (count || "NÃO ENCONTRADO"));
  });
  
  Logger.log("\n=== TESTE COM buildHtml_ ===");
  var testDate = dates[dates.length - 1];
  var rows = getRowsFromDbCurrent_(db.dbSheet, [testDate]);
  var result = buildHtml_(rows, { editable: true });
  
  Logger.log("Contagem retornada: " + result.surgeryCount);
  Logger.log("Total de linhas (usos): " + result.rowCount);
  
  return result;
}

/**
 * DIAGNÓSTICO: Verifica por que um equipamento não aparece
 */
function debugEquipamento() {
  var nomeParaBuscar = "MICROSCÓPIO PENTERO (SEM FLUORESCÊNCIA)";
  
  Logger.log("=== DIAGNÓSTICO: " + nomeParaBuscar + " ===\n");
  
  // 1. Verifica no Catálogo
  Logger.log("1️⃣ VERIFICANDO CATÁLOGO:");
  var cat = getCatalog_({ allowCreate: false });
  var chaveNormalizada = normalizeForKey_(nomeParaBuscar);
  Logger.log("   Chave normalizada: '" + chaveNormalizada + "'");
  
  var rec = cat.map[chaveNormalizada];
  if (rec) {
    Logger.log("   ✅ ENCONTRADO no catálogo!");
    Logger.log("   - Descrição TASY: " + rec.tasy);
    Logger.log("   - Descrição: " + rec.desc);
    Logger.log("   - Equipe: " + rec.equipe);
    Logger.log("   - Ativo: " + rec.ativo);
    Logger.log("   - Quantidade: " + rec.quantidade);
    Logger.log("   - Manutenção: " + rec.manutencao);
    Logger.log("   - Disponível: " + Math.max(0, Number(rec.quantidade || 0) - Number(rec.manutencao || 0)));
  } else {
    Logger.log("   ❌ NÃO ENCONTRADO no catálogo!");
    Logger.log("   Mostrando chaves similares:");
    var count = 0;
    for (var key in cat.map) {
      if (key.indexOf("pentero") >= 0 || key.indexOf("microscopio") >= 0) {
        Logger.log("   - '" + key + "' → " + cat.map[key].desc);
        count++;
      }
    }
    if (count === 0) Logger.log("   (Nenhuma chave similar encontrada)");
  }
  
  // 2. Verifica no DB (Visão Atual)
  Logger.log("\n2️⃣ VERIFICANDO BANCO DE DADOS (Visão Atual):");
  var db = getOrCreateDb_();
  var dbData = db.dbSheet.getDataRange().getValues();
  var header = dbData[0];
  var colEquip = header.indexOf("Equipamento");
  var colActive = header.indexOf("Active");
  
  var encontrados = 0;
  for (var i = 1; i < dbData.length; i++) {
    var equipNome = String(dbData[i][colEquip] || "");
    if (equipNome.toUpperCase().indexOf("PENTERO") >= 0 && equipNome.toUpperCase().indexOf("SEM") >= 0) {
      encontrados++;
      Logger.log("   ✅ Linha " + (i+1) + ": " + equipNome + " (Active: " + dbData[i][colActive] + ")");
    }
  }
  if (encontrados === 0) {
    Logger.log("   ❌ Nenhum registro encontrado no DB");
  } else {
    Logger.log("   Total: " + encontrados + " registro(s)");
  }
  
  // 3. Verifica nos Snapshots
  Logger.log("\n3️⃣ VERIFICANDO SNAPSHOTS (Histórico):");
  var snapData = db.snapSheet.getDataRange().getValues();
  var snapHeader = snapData[0];
  var snapColEquip = snapHeader.indexOf("Equipamento");
  
  var snapEncontrados = 0;
  for (var j = 1; j < Math.min(snapData.length, 100); j++) {
    var snapEquipNome = String(snapData[j][snapColEquip] || "");
    if (snapEquipNome.toUpperCase().indexOf("PENTERO") >= 0 && snapEquipNome.toUpperCase().indexOf("SEM") >= 0) {
      snapEncontrados++;
    }
  }
  Logger.log("   Total (últimas 100 linhas): " + snapEncontrados + " registro(s)");
  
  Logger.log("\n=== FIM DO DIAGNÓSTICO ===");
  
  return {
    noBanco: encontrados,
    noSnapshot: snapEncontrados,
    noCatalogo: !!rec
  };
}


// =================================================================
// INTEGRAÇÃO COM PLANILHA DE PENDÊNCIAS (EXTERNAL SHEET)
// =================================================================

const PENDENCIAS_SHEET_ID = '18i78rQrTUUEmQxrKtJqapNTkiQ05tnHXSyBwm7Z_qjY'; // ID da planilha fornecida

/**
 * Retorna a lista de nomes das abas da planilha de pendências.
 * Usado para popular o dropdown de datas.
 */
function getPendenciasSheets() {
  try {
    var ss = SpreadsheetApp.openById(PENDENCIAS_SHEET_ID);
    var sheets = ss.getSheets();
    return sheets.map(function(s) { return s.getName(); });
  } catch (e) {
    Logger.log("Erro ao ler abas de pendências: " + e.message);
    throw new Error("Não foi possível acessar a planilha de pendências.");
  }
}

/**
 * Lê dados, formatação E intervalos mesclados (CORRIGIDO).
 */
function getPendenciasData(sheetName) {
  try {
    var ss = SpreadsheetApp.openById(PENDENCIAS_SHEET_ID);
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error("Aba não encontrada: " + sheetName);
    
    // Pega o intervalo com dados
    var range = sheet.getDataRange();
    
    // CORREÇÃO: getMergedRanges() deve ser chamado a partir do RANGE, não da SHEET
    var merges = range.getMergedRanges().map(function(r) {
      return {
        row: r.getRow() - 1,
        col: r.getColumn() - 1,
        numRows: r.getNumRows(),
        numCols: r.getNumColumns()
      };
    });

    return {
      values: range.getDisplayValues(),
      backgrounds: range.getBackgrounds(),
      fontColors: range.getFontColors(),
      fontWeights: range.getFontWeights(),
      alignments: range.getHorizontalAlignments(),
      widths: getColumnWidths_(sheet, range.getNumColumns()),
      merges: merges 
    };
  } catch (e) {
    throw new Error("Erro ao ler dados: " + e.message);
  }
}

// Função auxiliar para pegar larguras (adicione logo abaixo da anterior)
function getColumnWidths_(sheet, numCols) {
  var widths = [];
  for (var i = 1; i <= numCols; i++) {
    widths.push(sheet.getColumnWidth(i));
  }
  return widths;
}

/**
 * Salva os dados editados de volta na planilha de pendências.
 * @param {string} sheetName - Nome da aba.
 * @param {Array<Array>} data - Matriz de dados completa.
 */
function savePendenciasData(sheetName, data) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  
  try {
    var ss = SpreadsheetApp.openById(PENDENCIAS_SHEET_ID);
    var sheet = ss.getSheetByName(sheetName);
    if (!sheet) throw new Error("Aba não encontrada para salvar.");
    
    // Limpa conteúdo anterior para evitar sobras
    sheet.clearContents();
    
    if (data && data.length > 0) {
      sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
    }
    
    return { success: true };
  } catch (e) {
    throw new Error("Erro ao salvar: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Retorna o HTML do componente da página de Pendências.
 * (Crie um arquivo Page-Pendencias.html se preferir separar, mas vou incluir a lógica de carga aqui)
 */
function getPagePendencias() {
  return HtmlService.createHtmlOutputFromFile('Page-Pendencias').getContent();
}


/**
 * Desativa (remove da visão) todas as linhas de uma data específica.
 */
function deleteDateFromDb(dateStr) {
  var lock = LockService.getScriptLock();
  lock.waitLock(LOCK_TIMEOUT);
  
  try {
    var db = getOrCreateDb_();
    var sheet = db.dbSheet;
    var data = sheet.getDataRange().getValues();
    var header = data[0];
    var col = {
      DataKey: header.indexOf("DataKey")
    };
    
    var targetKey = dateKey_(dateStr);
    var rowsToKeep = [header];
    var changes = 0;

    // Varre e filtra (remove fisicamente)
    for (var i = 1; i < data.length; i++) {
      if (toKeyString_(data[i][col.DataKey]) === targetKey) {
        changes++;
      } else {
        rowsToKeep.push(data[i]);
      }
    }

    // Grava se houve mudança
    if (changes > 0) {
      sheet.clearContents();
      sheet.getRange(1, 1, rowsToKeep.length, header.length).setValues(rowsToKeep);
      // Limpa o cache para atualizar a lista de datas no front
      CacheService.getScriptCache().remove('ACTIVE_DATES_LIST');
    }
    
    return { success: true, count: changes };
    
  } catch(e) {
    throw new Error("Erro ao excluir data: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * FECHAMENTO EM LOTE
 * Recebe uma lista de datas, gera os PDFs, fecha os dias no DB e envia 1 e-mail consolidado.
 */
/**
 * Fechamento em Lote.
 * Agora suporta overrides completos (Notas + Linhas) para o dia atual.
 */
function batchFinalizeDates(dates, currentDayOverrides) {
  if (!dates || !dates.length) throw new Error("Nenhuma data.");
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);

  try {
    var db = getOrCreateDb_();
    var recipients = getEmailRecipients_();
    var blobs = [];
    var processedDates = [];
    currentDayOverrides = currentDayOverrides || {}; 

    // Carrega Logo
    var logoBase64 = null;
    try {
      var logoFile = DriveApp.getFileById("1CKzoB8kPcpwQ2f8X8w-NXpU2Dzd9x76C");
      logoBase64 = 'data:' + logoFile.getMimeType() + ';base64,' + Utilities.base64Encode(logoFile.getBlob().getBytes());
    } catch (e) {}

    for (var i = 0; i < dates.length; i++) {
      var date = dates[i];
      
      // Prepara os overrides para ESTE dia específico
      var thisDayOverrides = {};
      
      // Se o dia do loop for o dia que estava aberto na tela (e veio com overrides)
      if (currentDayOverrides.date === date) {
          thisDayOverrides.dayNote = currentDayOverrides.dayNote;
          thisDayOverrides.generalNote = currentDayOverrides.generalNote;
          thisDayOverrides.rowOverrides = currentDayOverrides.rowObs; // <--- Passa o mapa de linhas
          
          // Garante persistência da nota do dia no banco
          if (thisDayOverrides.dayNote) {
             upsertDayNote({ date: date, note: thisDayOverrides.dayNote });
          }
      }

      // Gera PDF passando TUDO para o getPrintHtml
      var htmlContent = getPrintHtml({ 
          mode: 'current', 
          date: date,
          dayNoteOverride: thisDayOverrides.dayNote,
          generalNoteOverride: thisDayOverrides.generalNote,
          rowOverrides: thisDayOverrides.rowOverrides // <--- Força as obs específicas
      });
      
      if (logoBase64) htmlContent = htmlContent.replace(/https:\/\/lh3\.googleusercontent\.com\/d\/[^"]+/g, logoBase64);

      var pdfName = 'Forecast_' + dateKey_(date) + '.pdf';
      blobs.push(Utilities.newBlob(htmlContent, 'text/html', pdfName).getAs('application/pdf'));

      // Processos de banco (Snapshot e Arquivamento)
      createOneDaySnapshot_(db.snapSheet, db.dbSheet, date);
      var ns = getNotesSheets_();
      snapshotDayNote_(ns.snapNotes, ns.dayNotes, date);
      archiveDayInDb_(db.dbSheet, date);
      
      processedDates.push(date);
    }

    if (recipients && recipients.length > 0) {
      MailApp.sendEmail({
        to: Session.getActiveUser().getEmail(),
        bcc: recipients.join(","),
        subject: "Forecast Engenharia Clínica - Múltiplos Dias (" + processedDates.length + ")",
        htmlBody: "Seguem em anexo os forecasts para: <b>" + processedDates.join(", ") + "</b>.<br>Email automático consolidado.",
        attachments: blobs
      });
    }

    logAuditAction_("BATCH_CLOSE", { count: processedDates.length });
    return { success: true, count: processedDates.length };

  } catch (e) {
    throw new Error("Erro lote: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

// =================================================================
// CORREÇÃO DEFINITIVA - MÓDULO PACIENTES (COLE NO FINAL DO CODE.GS)
// =================================================================

/**
 * Função Principal: Busca dados para a página de Pacientes
 * Retorna objeto blindado contra erros para não quebrar a tela.
 */
function getPatientsPageData(date) {
  try {
    if (!date) throw new Error("Data não informada.");
    
    var db = getOrCreateDb_();
    
    // 1. Busca Linhas do Dia (Função padrão do sistema)
    var rows = getRowsFromDbCurrent_(db.dbSheet, [date]);
    
    // 2. Calcula Alertas e Dados Enriquecidos
    // (Usa as funções auxiliares definidas abaixo)
    var enhanced = buildEnhancedData_(rows); 
    var alertsHtml = buildAlertsPanelHtml_(enhanced.alertas);
    
    // 3. Define lista de equipamentos críticos baseada no cálculo acima
    var criticalEquip = {};
    if (enhanced.alertas.critico) {
      enhanced.alertas.critico.forEach(function(g) { criticalEquip[g.nome] = 'critico'; });
    }
    if (enhanced.alertas.alerta) {
      enhanced.alertas.alerta.forEach(function(g) { criticalEquip[g.nome] = 'alerta'; });
    }
    
    // 4. Processa Lista de Pacientes (Agrupamento por cirurgia)
    var uniqueSurgeries = {};
    var equipsByKey = {};
    
    rows.forEach(function(r) {
      var surgeryRawKey = r.dataKey + "|" + r.hora + "|" + r.sala + "|" + r.cir + "|" + r.paciente;
      var digest = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, surgeryRawKey);
      var safeId = digest.map(function(b){ var h=(b&0xFF).toString(16); return h.length===1?'0'+h:h; }).join('');

      if (!uniqueSurgeries[safeId]) {
        var idadeStr = calculateAge_(r.dtNasc); 
        uniqueSurgeries[safeId] = {
          surgeryId: safeId,
          hora: r.hora,
          paciente: r.paciente,
          idade: idadeStr,
          procedimento: r.proc,
          cirurgiao: r.cir,
          obs: r.obsPlanilha || "",
          userObs: r.obs || "",
          dbId: r.id,
          sala: r.sala,
          atendimento: r.atendimento || "",
          timestamp: timeToMinutes_(r.hora),
          equipamentos: [],    // Mantém lista geral por segurança
          equipamentosEng: [], // <--- LISTA APENAS ENGENHARIA
          equipamentosCme: []  // <--- LISTA APENAS CME
        };
        equipsByKey[safeId] = [];
      }
      
      if (r.eq && equipsByKey[safeId].indexOf(r.eq) === -1) {
        equipsByKey[safeId].push(r.eq);
        uniqueSurgeries[safeId].equipamentos.push(r.eq);
        
        // Separação por Equipe
        if (r.team === 'CME') {
           uniqueSurgeries[safeId].equipamentosCme.push(r.eq);
        } else {
           // Assume Engenharia Clínica por padrão para o resto
           uniqueSurgeries[safeId].equipamentosEng.push(r.eq);
        }
      }
    });
    
    var listaPacientes = Object.keys(uniqueSurgeries).map(function(key){
      return uniqueSurgeries[key];
    }).sort(function(a,b){
      return a.timestamp - b.timestamp;
    });
    
    // 5. Busca Meta Dados (Status, Checks) da aba PATIENTS_META
    // 5. Busca Meta Dados (Status, Checks)
    var idsList = listaPacientes.map(function(s){ return s.surgeryId; });
    var surgeriesMeta = getPatientsSurgeriesMeta_(date, idsList);

    // 6. NOVO: Cria o Mapa de Cores do Catálogo para o CME
    // Lê o catálogo inteiro (cacheado) para mapear Nome -> Cor
    var catalog = getCatalog_({ allowCreate: false });
    var colorMap = {};
    if (catalog && catalog.map) {
        for (var k in catalog.map) {
            var rec = catalog.map[k];
            // Se tiver cor definida, salva. Se não, usa null (o front usará padrão)
            if (rec.desc && rec.cor) {
                colorMap[rec.desc] = rec.cor;
            }
        }
    }

    return {
      alertsHtml: alertsHtml, 
      lista: listaPacientes,
      meta: surgeriesMeta,
      criticalEquipment: criticalEquip,
      colorMap: colorMap // <--- Envia o mapa de cores
    };
    
  } catch (e) {
    Logger.log("ERRO FATAL em getPatientsPageData: " + e.message);
    // Retorna estrutura vazia mas válida para não travar o JS do navegador
    return {
      error: e.message,
      alertsHtml: '<div class="alert alert-danger">Erro no servidor: ' + e.message + '</div>',
      lista: [],
      meta: {},
      criticalEquipment: {}
    };
  }
}

/**

//** AUXILIAR: Lê os metadados salvos (status, checks) */
function getPatientsSurgeriesMeta_(date, surgeryIds) {
  try {
    var ss = getOrCreateDb_().ss;
    var sheet = ss.getSheetByName('PATIENTS_META');
    if (!sheet) return {}; 
    
    var dKey = dateKey_(date);
    var allData = sheet.getDataRange().getValues();
    var result = {};
    
    for (var i = 1; i < allData.length; i++) {
      // Col 1: DateKey, Col 2: SurgeryId, Col 3: JSON
      if (String(allData[i][1]) === dKey && surgeryIds.indexOf(String(allData[i][2])) > -1) {
        try {
          result[String(allData[i][2])] = JSON.parse(allData[i][3]);
        } catch (e) {}
      }
    }
    return result;
  } catch (e) {
    return {};
  }
}



/** Salva os dados dos formulários da página de Pacientes */
function saveAllPatientsPageMeta(date, surgeriesData) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  
  try {
    var ss = getOrCreateDb_().ss;
    var sheet = ss.getSheetByName('PATIENTS_META');
    
    if (!sheet) {
      sheet = ss.insertSheet('PATIENTS_META');
      sheet.appendRow(["Date", "DateKey", "SurgeryId", "DataJSON", "UpdatedAt", "UpdatedBy", "CreatedAt"]);
    }
    
    var dKey = dateKey_(date);
    var allData = sheet.getDataRange().getValues();
    var nowStr = Utilities.formatDate(new Date(), 'America/Sao_Paulo', "yyyy-MM-dd HH:mm:ss");
    var userEmail = Session.getActiveUser().getEmail() || 'Sistema';
    
    // Para cada cirurgia no payload
    for (var surgeryId in surgeriesData) {
      var jsonStr = JSON.stringify(surgeriesData[surgeryId]);
      var rowIndex = -1;
      var createdAt = nowStr; // Default para novos registros
      
      // Procura se já existe
      for (var i = 1; i < allData.length; i++) {
        if (String(allData[i][1]) === dKey && String(allData[i][2]) === surgeryId) {
          rowIndex = i;
          createdAt = allData[i][6] || nowStr; // Mantém o createdAt original
          break;
        }
      }
      
      if (rowIndex > -1) {
        // Atualiza
        sheet.getRange(rowIndex + 1, 4).setValue(jsonStr);
        sheet.getRange(rowIndex + 1, 5).setValue(nowStr);
        sheet.getRange(rowIndex + 1, 6).setValue(userEmail);
      } else {
        // Insere nova linha
        sheet.appendRow([date, dKey, surgeryId, jsonStr, nowStr, userEmail, createdAt]);
      }
    }
    
    return { success: true, timestamp: nowStr, user: userEmail };
    
  } catch (e) {
    Logger.log("Erro em saveAllPatientsPageMeta: " + e.message);
    throw new Error("Falha ao salvar: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Auxiliar: Lê meta dados */
function getDayMeta_(date) {
  var ss = getOrCreateDb_().ss;
  var sheet = ss.getSheetByName('DATE_DETAILS');
  if (!sheet) return null;
  
  var dKey = dateKey_(date);
  var data = sheet.getDataRange().getValues();
  
  for (var i = 1; i < data.length; i++) {
    if (String(data[i][1]) === dKey) {
      try { return JSON.parse(data[i][2]); } catch(e){ return null; }
    }
  }
  return null;
}

/** Auxiliar: Calcula idade a partir de string de data (dd/mm/yyyy ou yyyy-mm-dd) */
function calculateAge_(dateStr) {
  if (!dateStr) return "";
  // Tenta parsear
  var d = null;
  if (dateStr instanceof Date) d = dateStr;
  else {
    var parts = String(dateStr).split(/[\/\-]/);
    if (parts.length === 3) {
      if (parts[0].length === 4) d = new Date(parts[0], parts[1]-1, parts[2]); // yyyy-mm-dd
      else d = new Date(parts[2], parts[1]-1, parts[0]); // dd/mm/yyyy
    }
  }
  
  if (!d || isNaN(d.getTime())) return dateStr; // Retorna original se falhar
  
  var today = new Date();
  var years = today.getFullYear() - d.getFullYear();
  var m = today.getMonth() - d.getMonth();
  if (m < 0 || (m === 0 && today.getDate() < d.getDate())) {
    years--;
  }
  
  if (years < 1) {
    // Se for bebê, mostra meses
    var months = (today.getFullYear() - d.getFullYear()) * 12 + (today.getMonth() - d.getMonth());
    if (today.getDate() < d.getDate()) months--;
    return months + " meses";
  }
  
  return years + " anos";
}

/** AUXILIAR: Gera o HTML do painel de alertas */
function buildAlertsPanelHtml_(alertas) {
  var html = [];
  if (!alertas) return "";

  if (alertas.critico.length > 0 || alertas.alerta.length > 0) {
    html.push('<div class="alert alert-warning border-start border-warning border-4 mb-3" role="alert">');
    html.push('<div class="d-flex align-items-center mb-2">');
    html.push('<span class="material-symbols-outlined me-2" style="font-size: 1.5rem;">warning</span>');
    html.push('<h5 class="mb-0">Atenção Necessária</h5>');
    html.push('</div>');
    
    if (alertas.critico.length > 0) {
      html.push('<div class="mb-1"><strong class="text-danger">🔴 Críticos (' + alertas.critico.length + ')</strong></div>');
      html.push('<ul class="mb-2 small">');
      alertas.critico.forEach(function(g) {
        var diff = g.peakUsage - g.disponivel;
        html.push('<li><strong>' + escapeHtml_(g.nome) + '</strong>: Uso ' + g.peakUsage + '/' + g.disponivel + ' (Faltam ' + diff + ')</li>');
      });
      html.push('</ul>');
    }
    if (alertas.alerta.length > 0) {
      html.push('<div class="mb-1"><strong class="text-warning">⚠️ No Limite (' + alertas.alerta.length + ')</strong></div>');
      html.push('<ul class="mb-0 small">');
      alertas.alerta.forEach(function(g) {
        html.push('<li><strong>' + escapeHtml_(g.nome) + '</strong>: Uso ' + g.peakUsage + '/' + g.disponivel + '</li>');
      });
      html.push('</ul>');
    }
    html.push('</div>');
  }
  return html.join('');
}


/** Retorna lista de equipamentos críticos (com alertas ou déficit) */
function getCriticalEquipment_(date) {
  try {
    var db = getOrCreateDb_();
    var allDbData = db.dbSheet.getDataRange().getValues();
    var catalog = getCatalogData_();
    
    var filtered = allDbData.filter(function(r) {
      return r[0] && dateKey_(r[0]) === dateKey_(date) && r[8] === true;
    });
    
    var alertas = calculateAlerts_(filtered, catalog);
    var criticalEquip = {};
    
    // Marca equipamentos críticos (déficit)
    alertas.critico.forEach(function(item) {
      criticalEquip[item.nome] = 'critico';
    });
    
    // Marca equipamentos de alerta (no limite)
    alertas.alerta.forEach(function(item) {
      if (!criticalEquip[item.nome]) {
        criticalEquip[item.nome] = 'alerta';
      }
    });
    
    return criticalEquip;
    
  } catch (e) {
    Logger.log("Erro em getCriticalEquipment_: " + e.message);
    return {};
  }
}

/**
 * Constrói o HTML para a seção de Destaques (Especial em Roxo, Crítico em Vermelho).
 * @param {Object} specialMap - Mapa { "Nome Equip": true }
 * @param {Object} criticalMap - Mapa { "Nome Equip": {usos, disp, deficit} }
 */
function buildSpecialCriticalHtml_(specialMap, criticalMap) {
  var html = [];
  var processed = {}; // Para evitar duplicar se for Especial E Crítico (mostraremos como Crítico pois é mais grave, ou ambos?)
  // Regra: Se for Crítico, ganha badge vermelha. Se for Especial e não crítico, badge roxa.
  
  // 1. Processar Críticos (Prioridade Alta)
  for (var eq in criticalMap) {
    var data = criticalMap[eq];
    html.push('<span class="eq-badge critical">🔴 ' + escapeHtml_(eq) + ' (Déficit: -' + data.deficit + ')</span>');
    processed[eq] = true;
  }

  // 2. Processar Especiais (Checkboxes)
  for (var eq in specialMap) {
    if (!processed[eq]) { // Se já não foi exibido como crítico
      html.push('<span class="eq-badge status-special">🟣 ' + escapeHtml_(eq) + ' (Especial)</span>');
    } else {
      // Se já é crítico, mas também é especial, podemos adicionar um indicador extra ou deixar como crítico.
      // Vamos deixar como crítico pois o déficit é o problema maior, mas o usuário saberá que marcou.
    }
  }

  if (html.length === 0) return "";
  return html.join(' ');
}

/**
 * Desativa (Active = FALSE) TODOS os registros atualmente ativos no banco de dados.
 */
function deleteAllActiveDatesFromDb() {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);

  try {
    var db = getOrCreateDb_();
    var sheet = db.dbSheet;
    var data = sheet.getDataRange().getValues();
    var header = data[0];
    var colActive = header.indexOf("Active");

    if (colActive === -1) throw new Error("Coluna Active não encontrada.");

    var changes = 0;
    var updates = [];

    // Varre e desativa tudo que estiver TRUE
    for (var i = 1; i < data.length; i++) {
      if (isTrue_(data[i][colActive])) {
        data[i][colActive] = "FALSE";
        changes++;
      }
    }

    if (changes > 0) {
      sheet.getRange(1, 1, data.length, data[0].length).setValues(data);
      CacheService.getScriptCache().remove('ACTIVE_DATES_LIST');
    }

    logAuditAction_("DELETE_ALL_DATES", { count: changes });

    return { success: true, count: changes };

  } catch (e) {
    Logger.log("Erro em deleteAllActiveDatesFromDb: " + e.message);
    throw new Error("Falha ao excluir todos: " + e.message);
  } finally {
    lock.releaseLock();
  }
}


var NOME_ARQUIVO_FORECAST = "mapa_forecast_hsl.json";

function atualizarJsonForecastNoDrive() {
  try {
    // 1. Conecta no Banco de Dados
    var db = getOrCreateDb_(); 
    var sheet = db.dbSheet; 
    
    if (!sheet) {
      Logger.log("ERRO: Aba 'DB' não encontrada.");
      return;
    }

    // 2. Lê todos os dados
    var data = sheet.getDataRange().getValues();
    if (data.length < 2) return; 

    // Mapa para agrupar cirurgias por Atendimento
    // Chave = Atendimento, Valor = Objeto da Cirurgia
    var mapaCirurgias = {}; 
    
    // 3. Loop pelos dados (Pula cabeçalho)
    for (var i = 1; i < data.length; i++) {
      var row = data[i];
      
      // Mapeamento das colunas baseado na sua descrição:
      // 0:ID, 1:Data, 2:DataKey, 3:Hora, 4:Paciente, 5:DtNascimento, 
      // 6:Cirurgiao, 7:Procedimento, 8:Sala, 9:Equipamento, 
      // 10:EquipamentoKey, 11:DuracaoMin, 12:Atendimento

      var atendimento = String(row[12]).trim();
      var equipamento = String(row[9]).trim(); // Coluna J

      // Verifica se tem atendimento válido
      if (atendimento && atendimento !== "" && atendimento !== "undefined") {
        
        // Se essa cirurgia AINDA NÃO foi processada, cria o objeto base
        if (!mapaCirurgias[atendimento]) {
          
          // --- TRATAMENTO DA SALA (Lógica original mantida) ---
          var rawSala = String(row[8] || "").toUpperCase(); 
          var salaFormatada = "";
          
          var bloco = "";
          if (rawSala.indexOf("CCD") > -1) bloco = "D";
          else if (rawSala.indexOf("CCC") > -1) bloco = "C";
          else if (rawSala.indexOf("D0") > -1 || rawSala.indexOf("D1") > -1) bloco = "D";
          else if (rawSala.indexOf("C0") > -1 || rawSala.indexOf("C1") > -1) bloco = "C";
          
          var matchNumero = rawSala.match(/(\d+)/);
          
          if (bloco !== "" && matchNumero) {
            var numero = matchNumero[0];
            if (numero.length === 1) numero = "0" + numero;
            salaFormatada = bloco + numero; 
          } else {
            salaFormatada = rawSala.replace(/\s+/g, ' ').trim(); 
          }
          // ------------------------------------------------

          mapaCirurgias[atendimento] = {
            atendimento: atendimento,        // Col M
            paciente:    String(row[4]).trim(),      // Col E
            sala:        salaFormatada,              // Col I (Tratada)
            cirurgiao:   String(row[6]).trim(),      // Col G
            procedimento:String(row[7]).trim(),      // Col H
            equipamentos: [] // Array vazio para receber os equipamentos
          };
        }

        // Adiciona o equipamento à lista desta cirurgia (se não estiver vazio)
        // Verifica duplicidade para evitar repetir o mesmo equipamento na lista
        if (equipamento && equipamento !== "" && mapaCirurgias[atendimento].equipamentos.indexOf(equipamento) === -1) {
          mapaCirurgias[atendimento].equipamentos.push(equipamento);
        }
      }
    }
    
    // Converte o Mapa de volta para um Array (Lista) para o JSON
    var dadosFinais = [];
    for (var key in mapaCirurgias) {
      if (mapaCirurgias.hasOwnProperty(key)) {
        dadosFinais.push(mapaCirurgias[key]);
      }
    }
    
    // 4. Salva no Drive
    var jsonString = JSON.stringify(dadosFinais);
    var arquivos = DriveApp.getFilesByName(NOME_ARQUIVO_FORECAST);
    
    var arquivoFinal;
    if (arquivos.hasNext()) {
      arquivoFinal = arquivos.next();
      arquivoFinal.setContent(jsonString);
    } else {
      arquivoFinal = DriveApp.createFile(NOME_ARQUIVO_FORECAST, jsonString, MimeType.PLAIN_TEXT);
    }
    
    arquivoFinal.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
    
    Logger.log("SUCESSO: Forecast atualizado com " + dadosFinais.length + " cirurgias únicas (agrupadas). ID: " + arquivoFinal.getId());

  } catch (e) {
    Logger.log("ERRO FATAL: " + e.message);
  }
}

function descobrirQualPlanilha() {
  try {
    // Tenta pegar o ID salvo nas propriedades
    var props = PropertiesService.getScriptProperties();
    var id = props.getProperty('DB_SPREADSHEET_ID');
    
    if (id) {
      var ss = SpreadsheetApp.openById(id);
      Logger.log("=== PLANILHA VINCULADA ===");
      Logger.log("Nome: " + ss.getName());
      Logger.log("ID: " + id);
      Logger.log("URL: " + ss.getUrl());
      Logger.log("=========================");
    } else {
      Logger.log("Nenhum ID de planilha encontrado nas propriedades deste script.");
    }
  } catch (e) {
    Logger.log("Erro: " + e.message);
  }
}

function verificarConexaoBanco() {
  try {
    // Usa a mesma função que o exportador usa
    var db = getOrCreateDb_();
    var ss = db.ss;
    var sheet = db.dbSheet;
    
    Logger.log("=== PLANILHA CONECTADA ===");
    Logger.log("Nome do Arquivo: " + ss.getName());
    Logger.log("ID do Arquivo: " + ss.getId());
    Logger.log("URL (Clique para abrir): " + ss.getUrl());
    Logger.log("Aba de Dados (DB) existe? " + (sheet ? "SIM" : "NÃO"));
    Logger.log("Total de Linhas na DB: " + sheet.getLastRow());
    Logger.log("==========================");
    
  } catch (e) {
    Logger.log("Erro: " + e.message);
  }
}


// =================================================================
// INTEGRAÇÃO SEGURA COM LAUNCHER (JSON VIA DRIVE)
// =================================================================

// =================================================================
// 2. GRAVAÇÃO (POST) - Salva Logs na Planilha Externa
// =================================================================
function doPost(e) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);

  try {
    var data = JSON.parse(e.postData.contents);
    
    // AQUI ESTÁ O TRUQUE: Abre a planilha externa pelo ID
    var ss = SpreadsheetApp.openById(ID_PLANILHA_LOGS);
    var sheet = ss.getSheetByName("LOGS");
    
    // Cria a aba e cabeçalho na planilha externa se não existir
    if (!sheet) {
      sheet = ss.insertSheet("LOGS");
      // Limpa planilhas padrão vazias se quiser
      var sheet1 = ss.getSheetByName("Página1"); 
      if(sheet1) ss.deleteSheet(sheet1);

      sheet.appendRow([
        "Data/Hora", "Atendimento", "Sala", "Paciente", 
        "Cirurgião", "Procedimento", "Técnico Resp.", "Itens Checklist"
      ]);
      sheet.setFrozenRows(1);
      sheet.getRange("A1:H1").setFontWeight("bold");
    }
    
    var timestamp = Utilities.formatDate(new Date(), "America/Sao_Paulo", "dd/MM/yyyy HH:mm:ss");
    
    // Escreve na planilha externa
    sheet.appendRow([
      timestamp,
      "'" + data.atendimento,
      data.sala,
      data.paciente,
      data.cirurgiao,
      data.procedimento,
      data.usuario,
      data.itens
    ]);
    
    return ContentService.createTextOutput("Sucesso");
    
  } catch(err) {
    return ContentService.createTextOutput("Erro: " + err.message);
  } finally {
    lock.releaseLock();
  }
}

// =================================================================
// FUNÇÃO AUXILIAR DE LEITURA (IGUAL A ANTERIOR, SÓ ADAPTADA)
// =================================================================
function exportarEquipamentosParaJson() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet(); // Lê a planilha atual (Forecast)
    var sheet = ss.getSheetByName("EQUIPAMENTOS");
    
    if (!sheet) return jsonResponse(["Erro: Aba EQUIPAMENTOS não encontrada"]);

    var lastRow = sheet.getLastRow();
    if (lastRow < 2) return jsonResponse([]); 

    // Lê Colunas B, C, D
    var range = sheet.getRange(2, 2, lastRow - 1, 3); 
    var values = range.getValues();
    
    var listaUnica = {};
    
    for (var i = 0; i < values.length; i++) {
      var nome = String(values[i][0]).trim();
      var equipe = String(values[i][1]).toUpperCase().trim();
      var status = String(values[i][2]).toUpperCase().trim();

      var isEngenharia = (equipe === "ENGENHARIA CLÍNICA" || equipe === "ENGENHARIA CLINICA");
      var isAtivo = (status === "ATIVO" || status === "TRUE" || status === "VERDADEIRO" || values[i][2] === true);

      if (nome !== "" && isEngenharia && isAtivo) {
        listaUnica[nome] = true;
      }
    }

    var listaFinal = Object.keys(listaUnica);
    listaFinal.sort();

    return ContentService.createTextOutput(JSON.stringify(listaFinal))
      .setMimeType(ContentService.MimeType.JSON);

  } catch (e) {
    return ContentService.createTextOutput(JSON.stringify([]))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

function jsonResponse(data) {
  return ContentService.createTextOutput(JSON.stringify(data)).setMimeType(ContentService.MimeType.JSON);
}


function FORCAR_PERMISSOES() {
  // Substitua pelo ID da sua planilha de Logs que você configurou no script
  var id = "1RUnXvdt1SMfJf_uFbVIh2OjkBiPXTkJlAZir7BWGQ0A"; 
  
  var ss = SpreadsheetApp.openById(id);
  Logger.log("Conectado com sucesso na planilha: " + ss.getName());
}

function TESTAR_CONEXAO() {
  // Tenta abrir a planilha de logs para forçar o pedido de permissão
  var ss = SpreadsheetApp.openById(ID_PLANILHA_LOGS);
  Logger.log("SUCESSO! Conectado à planilha: " + ss.getName());
}

function TESTE_FINAL() {
  // COLE O ID DA PLANILHA DE LOGS AQUI DENTRO, SUBSTITUINDO O TEXTO
  // Exemplo: var id = "1Hk-xyz_abc123";
  var id = "ID_PLANILHA_LOGS"; 
  
  try {
    var ss = SpreadsheetApp.openById(id);
    Logger.log("✅ SUCESSO! Conectado em: " + ss.getName());
    
    // Teste de escrita simples
    var sheet = ss.getSheetByName("LOGS");
    if(!sheet) sheet = ss.insertSheet("LOGS");
    sheet.appendRow([new Date(), "Teste de Conexão OK"]);
    Logger.log("✅ Escrita realizada com sucesso.");
    
  } catch (e) {
    Logger.log("❌ ERRO: " + e.message);
  }
}


/**
 * PROCESSADOR DE SUPRIMENTOS
 * Lê o Excel específico e vincula à cirurgia existente via Metadados.
 */
/**
 * PROCESSADOR DE SUPRIMENTOS (Inteligente)
 * Lê o Excel e vincula à cirurgia. 
 * Suporta múltiplas datas no mesmo arquivo se houver coluna "Data".
 */
function processSuppliesDataDirect(values, rawDates, filename, fallbackDateStr) {
  try {
    return processSuppliesDataDirect_(values, rawDates, filename, fallbackDateStr);
  } catch (e) {
    Logger.log("Erro em processSuppliesDataDirect: " + e.message);
    throw new Error(e.message);
  }
}

function processSuppliesFile(base64, filename, fallbackDateStr) {
  try {
    // 1. Converter e Ler Excel
    var fileId = saveTempFile_(base64, filename);
    var ss = SpreadsheetApp.openById(fileId);
    ss.setSpreadsheetLocale('pt_BR');
    SpreadsheetApp.flush();
    var sheet = ss.getSheets()[0];
    var values = sheet.getDataRange().getDisplayValues();
    
    // Mapeia colunas de data possíveis para buscar rawDates
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    var idxData = findColIndex_(header, "Data"); 
    if (idxData === -1) idxData = findColIndex_(header, "Data Cirurgia");
    if (idxData === -1) idxData = findColIndex_(header, "Dt Cirurgia");

    var rawDates = [];
    if (idxData > -1) {
      rawDates = sheet.getRange(1, idxData + 1, sheet.getLastRow(), 1).getValues().map(function(r){ return r[0]; });
    }

    // Limpeza imediata
    try { Drive.Files.update({ trashed: true }, fileId); } catch(e) {}

    return processSuppliesDataDirect_(values, rawDates, filename, fallbackDateStr);
  } catch (e) {
    Logger.log("Erro em processSuppliesFile: " + e.message);
    throw new Error(e.message);
  }
}

function processSuppliesDataDirect_(values, rawDates, filename, fallbackDateStr) {
  var lock = LockService.getScriptLock();
  lock.waitLock(30000); 

  try {
    if (!values || values.length < 2) throw new Error("Arquivo vazio ou sem cabeçalho.");

    // 2. Mapear Colunas
    var header = values[0].map(function(h){ return (h || "").toString().trim(); });
    
    var idxData = findColIndex_(header, "Data"); 
    if (idxData === -1) idxData = findColIndex_(header, "Data Cirurgia");
    if (idxData === -1) idxData = findColIndex_(header, "Dt Cirurgia");

    if (idxData === -1 && !fallbackDateStr) {
      throw new Error("Não foi encontrada coluna de 'Data' no arquivo e nenhuma data padrão foi selecionada.");
    }

    // Converte datas serializadas do JSON do cliente de volta para objetos Date
    if (rawDates && rawDates.length > 0) {
      rawDates = rawDates.map(function(val) {
        if (typeof val === 'string' && (val.indexOf('-') > -1 || val.indexOf('T') > -1)) {
          var d = new Date(val);
          if (!isNaN(d.getTime())) return d;
        }
        return val;
      });
    }

    // Leitura nativa de datas (evita ambiguidades de formato de string)
    var resolvedDates = [];
    if (idxData > -1) {
      try {
        if (!rawDates || rawDates.length === 0) {
          rawDates = values.map(function(row){ return row[idxData]; });
        }
        resolvedDates = resolveDateValues_(rawDates, values, idxData);
      } catch(e) {
        Logger.log("Erro ao carregar/resolver datas nativas do Excel de Suprimentos: " + e.message);
      }
    }

    var colMap = {
      hora: findColIndex_(header, "Hora"),
      sala: findColIndex_(header, "Sala"),
      paciente: findColIndex_(header, "Paciente"),
      convenio: findColIndex_(header, "Convênio"),
      idade: findColIndex_(header, "Idade"),
      proc: findColIndex_(header, "Procedimento"),
      cirurgiao: findColIndex_(header, "Médico cirurgião"),
      obs: findColIndex_(header, "Observação"),
      equip: findColIndex_(header, "Equipamentos"),
      solicitacao: findColIndex_(header, "Solicitação médica"),
      necessidades: findColIndex_(header, "Necessidades especiais")
    };

    if (colMap.paciente === -1) throw new Error("Coluna 'Paciente' não encontrada.");

    // 3. Carregar TODAS as cirurgias ativas do ForecastDB para match (Memória)
    var db = getOrCreateDb_();
    var dbData = db.dbSheet.getDataRange().getValues();
    var dbHeader = dbData[0];
    
    var idxId = dbHeader.indexOf("ID");
    var idxDbData = dbHeader.indexOf("Data"); 
    var idxPac = dbHeader.indexOf("Paciente");
    
    // Cria índice complexo: { "DD/MM/YYYY | NOME_PACIENTE": ID_CIRURGIA }
    // Isso permite achar a cirurgia sabendo a data e o paciente
    var dbMap = {}; 
    
    for (var i = 1; i < dbData.length; i++) {
      if (isTrue_(dbData[i][dbHeader.indexOf("Active")])) {
        var rowDate = toDisplayDate_(dbData[i][idxDbData]); // "dd/MM/yyyy"
        var pName = normalizeForKey_(dbData[i][idxPac]);
        
        // Chave composta: DATA + PACIENTE (primeiro e ultimo nome)
        // Isso resolve o problema de homônimos em dias diferentes
        var pParts = pName.split(" ");
        var pSimple = (pParts[0] + "|" + (pParts.length > 1 ? pParts[pParts.length-1] : "")).trim();
        
        var key = rowDate + "|" + pSimple;
        dbMap[key] = dbData[i][idxId];
      }
    }

    // 4. Processar Linhas do Excel
    var matches = 0;
    var updatesByDate = {}; // { "dd/MM/yyyy": { surgeryId: data } }

    for (var r = 1; r < values.length; r++) {
      var row = values[r];
      var pacRaw = safeCell_(row[colMap.paciente]);
      if (!pacRaw) continue;

      // Define a data desta linha
      var rowDateStr = "";
      if (idxData > -1) {
        rowDateStr = resolvedDates[r] || "";
      }
      // Se falhou ou não tem coluna, usa fallback
      if (!rowDateStr || rowDateStr === "") rowDateStr = fallbackDateStr;

      if (!rowDateStr) continue; // Pula se não tiver data nenhuma

      // Tenta encontrar a cirurgia no DB
      var pNameSrc = normalizeForKey_(pacRaw);
      var pPartsSrc = pNameSrc.split(" ");
      var pSimpleSrc = (pPartsSrc[0] + "|" + (pPartsSrc.length > 1 ? pPartsSrc[pPartsSrc.length-1] : "")).trim();
      
      var searchKey = rowDateStr + "|" + pSimpleSrc;
      var surgeryId = dbMap[searchKey];

      if (surgeryId) {
        // Monta o objeto de dados
        var necEspeciais = safeCell_(row[colMap.necessidades]).toLowerCase();
        var isLatex = (necEspeciais.indexOf("latex") > -1 || necEspeciais.indexOf("látex") > -1);

        var procText = safeCell_(row[colMap.proc]);
        var obsText = safeCell_(row[colMap.obs]);
        var salaText = safeCell_(row[colMap.sala]);

        // Auto-detect alerts from Suprimentos excel columns too!
        var autoFlags = detectAutoFlagsFromText_(procText, obsText + " " + necEspeciais, salaText);

        var supplyData = {
          hora: safeCell_(row[colMap.hora]),
          sala: salaText,
          convenio: safeCell_(row[colMap.convenio]),
          idade: safeCell_(row[colMap.idade]),
          proc: procText,
          obs: obsText,
          equipamentos: safeCell_(row[colMap.equip]), // Consignados/OPME
          latex: isLatex || autoFlags.isLatex,
          isLocacao: autoFlags.isLocacao, // Mark locacao if auto-detected!
          updatedAt: new Date().getTime()
        };

        // Agrupa por data para salvamento em lote
        if (!updatesByDate[rowDateStr]) updatesByDate[rowDateStr] = {};
        updatesByDate[rowDateStr][surgeryId] = supplyData;
        matches++;
      }
    }

    // 5. Salvar no Banco (Metadados) em Lote por Data
    var datesUpdated = [];
    for (var dateKey in updatesByDate) {
      if (updatesByDate.hasOwnProperty(dateKey)) {
        updateSurgeryMetaBatch_(dateKey, updatesByDate[dateKey], 'suprimentos');
        datesUpdated.push(dateKey);
      }
    }

    logAuditAction_("UPLOAD_SUPPLIES", { filename: filename, matches: matches, dates: datesUpdated });

    return { 
      success: true, 
      message: `Processado! ${matches} vínculos em ${datesUpdated.length} datas detectadas.` 
    };

  } catch (e) {
    Logger.log("Erro processSuppliesDataDirect_: " + e.message);
    throw new Error(e.message);
  } finally {
    lock.releaseLock();
  }
}

// === AUXILIARES NOVOS (Adicione abaixo da função acima) ===

function saveTempFile_(base64, filename) {
  var bytes = Utilities.base64Decode(base64);
  var blob = Utilities.newBlob(bytes, MimeType.MICROSOFT_EXCEL, filename);
  var file = Drive.Files.create({ name: "TEMP_" + filename, mimeType: MimeType.GOOGLE_SHEETS }, blob);
  return file.id;
}

function generateMatchKey_(pacienteNorm, cirurgiaoNorm) {
  var p = pacienteNorm.split(" ");
  var c = cirurgiaoNorm.split(" ");
  // Chave = PrimeiroNomePac + UltimoNomePac + PrimeiroNomeMed
  var pFirst = p[0] || "";
  var pLast = p.length > 1 ? p[p.length-1] : "";
  var cFirst = c[0] || "";
  return (pFirst + "|" + pLast + "|" + cFirst);
}

/**
 * Atualiza o JSON na aba PATIENTS_META sem apagar dados de outros setores
 */
/**
 * Atualiza o JSON na aba PATIENTS_META com lógica de chaves compartilhadas (Sincronia Total)
 */
function updateSurgeryMetaBatch_(dateStr, updatesMap, namespace) {
  var ss = getOrCreateDb_().ss;
  var metaSheet = ss.getSheetByName('PATIENTS_META');
  
  // Garante cabeçalho
  if (metaSheet.getLastRow() === 0) {
    metaSheet.appendRow(["Date", "DateKey", "SurgeryId", "DataJSON", "UpdatedAt", "UpdatedBy", "CreatedAt"]);
  }

  var allData = metaSheet.getDataRange().getValues();
  var dKey = dateKey_(dateStr);
  var nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
  var user = Session.getActiveUser().getEmail();

  // === LISTA DE CHAVES COMPARTILHADAS (GLOBAL) ===
  // Se qualquer setor salvar um desses itens, ele vai para a área 'geral'
  // e aparecerá automaticamente para todos os outros setores.
  var SHARED_KEYS = [
    'isRobotica', 
    'isHibrida', 
    'isLatex', 
    'isLocacao',
    'isCercar', 
    'isSemFormulario', 
    'isMatConsig', 
    'txtMatConsig' // O texto do mat consignado também deve ser geral
  ];

  // Mapeia onde está cada cirurgia na planilha Meta
  var rowMap = {}; 
  for (var i = 1; i < allData.length; i++) {
    if (String(allData[i][1]) === dKey) {
      rowMap[String(allData[i][2])] = i;
    }
  }

  var newRows = [];
  var changesMade = false;
  
  for (var sId in updatesMap) {
    var incomingData = updatesMap[sId]; // Dados que vieram da tela
    var rowIndex = rowMap[sId];
    var finalJson = {};
    
    // 1. Recupera o JSON existente
    if (rowIndex !== undefined) {
      try { finalJson = JSON.parse(allData[rowIndex][3]); } catch(e) { finalJson = {}; }
    }

    // Garante que os objetos base existem
    if (!finalJson['geral']) finalJson['geral'] = {};
    if (!finalJson[namespace]) finalJson[namespace] = {};

    // 2. Processa as chaves com a REGRA DE COMPARTILHAMENTO
    for (var key in incomingData) {
      if (incomingData.hasOwnProperty(key)) {
        var value = incomingData[key];

        if (SHARED_KEYS.indexOf(key) > -1) {
          // É uma chave compartilhada -> Salva em GERAL (Visível p/ todos)
          finalJson['geral'][key] = value;
        } else {
          // É uma chave específica -> Salva no SETOR ATUAL
          finalJson[namespace][key] = value;
        }
      }
    }

    var jsonStr = JSON.stringify(finalJson);

    // 3. Grava na Planilha (Memória ou Nova Linha)
    if (rowIndex !== undefined) {
      // Atualiza linha existente na matriz allData em memória
      allData[rowIndex][3] = jsonStr;
      allData[rowIndex][4] = nowStr;
      allData[rowIndex][5] = user;
      changesMade = true;
    } else {
      // Cria nova linha
      newRows.push([dateStr, dKey, sId, jsonStr, nowStr, user, nowStr]);
    }
  }

  // 4. Grava em lote as atualizações se houverem alterações
  if (changesMade) {
    metaSheet.getRange(1, 1, allData.length, allData[0].length).setValues(allData);
  }

  if (newRows.length > 0) {
    metaSheet.getRange(metaSheet.getLastRow() + 1, 1, newRows.length, 7).setValues(newRows);
  }
  
  // Força atualização para garantir que a próxima leitura pegue os dados
  SpreadsheetApp.flush();
}

/**
 * Endpoint Público: Salva dados de um departamento específico.
 * Chamado pelo botão "Salvar Tudo" da tela de Pacientes.
 * @param {string} dateStr - Data dd/MM/yyyy
 * @param {Object} updatesMap - Objeto com os dados { surgeryId: { ... } }
 * @param {string} viewMode - Modo da tela ('EngClinica', 'Suprimentos', etc)
 */
function saveDepartmentData(dateStr, updatesMap, viewMode) {
  var lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    // Mapeia o nome da View para a chave interna do JSON
    var namespaceMap = {
      'EngClinica': 'engenharia', // Compatibilidade
      'Suprimentos': 'suprimentos',
      'CME': 'cme',
      'CentroCirurgico': 'cc',
      'Agendamento': 'agendamento'
    };
    
    var namespace = namespaceMap[viewMode] || viewMode.toLowerCase();
    
    // Chama a função interna inteligente que faz o merge (já adicionada no passo anterior)
    updateSurgeryMetaBatch_(dateStr, updatesMap, namespace);
    
    return { success: true };
  } catch(e) {
    Logger.log("Erro em saveDepartmentData: " + e.message);
    throw new Error(e.message);
  } finally {
    lock.releaseLock();
  }
}



/**
 * Detecta flags automáticas (Robótica, Híbrida, Látex) baseadas em texto de sala e equipamento.
 */
function detectAutoFlags_(sala, equipamentoTexto) {
  var s = normalize_(sala || "");
  var e = normalize_(equipamentoTexto || "");
  
  var flags = { isRobotica: false, isHibrida: false, isLatex: false };

  // 1. Robótica: Procura por 'robo', 'robotica', 'davinci', 'mako', 'rosa'
  if (/(robo|robotica|davinci|mako|rosa)/.test(s) || /(robo|robotica|davinci|mako|rosa)/.test(e)) {
    flags.isRobotica = true;
  }

  // 2. Híbrida: Procura por 'hibrida'
  if (/hibrida/.test(s) || /hibrida/.test(e)) {
    flags.isHibrida = true;
  }

  // 3. Látex: Procura por 'latex' ou 'alergia'
  if (/(latex|látex|alergia)/.test(s) || /(latex|látex|alergia)/.test(e)) {
    flags.isLatex = true;
  }

  return flags;
}

/**
 * Detecta flags automáticas (Robótica, Híbrida, Látex, Locação) baseadas em procedimento, observação e sala.
 */
function detectAutoFlagsFromText_(proc, obs, sala) {
  var p = normalize_(proc || "");
  var o = normalize_(obs || "");
  var s = normalize_(sala || "");
  
  var flags = { isRobotica: false, isHibrida: false, isLatex: false, isLocacao: false };

  // 1. Robótica: Sala contendo "ROB" ou termos "robô", "robótica", "da vinci"
  if (s.indexOf("rob") > -1 || 
      /(robo|robotica|da vinci|davinci|mako|rosa)/.test(p) || 
      /(robo|robotica|da vinci|davinci|mako|rosa)/.test(o)) {
    flags.isRobotica = true;
  }

  // 2. Híbrida: Sala contendo "HIB" ou termos "híbrida", "hibrido", "arco", "hemodinâmica"
  if (s.indexOf("hib") > -1 || 
      /(hibrida|hibrido|arco|hemodinamica)/.test(p) || 
      /(hibrida|hibrido|arco|hemodinamica)/.test(o)) {
    flags.isHibrida = true;
  }

  // 3. Látex: Termos "látex", "latex", "alergia a látex"
  if (/(latex|alergia.*latex)/.test(p) || 
      /(latex|alergia.*latex)/.test(o) || 
      /(latex|alergia.*latex)/.test(s)) {
    flags.isLatex = true;
  }

  // 4. Locação: Termos "locação", "aluguel", "alugar", "arrendar"
  if (/(locacao|aluguel|alugar|arrendar)/.test(p) || 
      /(locacao|aluguel|alugar|arrendar)/.test(o) || 
      /(locacao|aluguel|alugar|arrendar)/.test(s)) {
    flags.isLocacao = true;
  }

  return flags;
}

/**
 * Busca dados para a tela de Uploads:
 * 1. Último status de cada tipo (Engenharia, Suprimentos).
 * 2. Lista dos últimos 10 envios gerais.
 */
/**
 * Busca dados para a tela de Uploads:
 * 1. Último status de cada tipo (Engenharia, Suprimentos).
 * 2. Lista dos últimos 10 envios gerais.
 */
/**
 * Busca dados para a tela de Uploads (Versão Blindada contra erros de Data)
 */
/**
/**
/**
 * Busca dados para a tela de Uploads com CACHE (Versão Otimizada V2)
 */
function getUploadDashboardData() {
  var cache = CacheService.getScriptCache();
  // Chave V2 para garantir que não pegue dados velhos
  var CACHE_KEY = 'UPLOAD_DASHBOARD_DATA_V2';
  
  // 1. TENTATIVA RÁPIDA: Verifica se os dados já estão na memória
  var cached = cache.get(CACHE_KEY);
  if (cached) {
    try {
      return JSON.parse(cached);
    } catch (e) {
      cache.remove(CACHE_KEY); // Se o cache estiver ruim, limpa e continua
    }
  }

  // 2. LEITURA LENTA: Vai na planilha buscar os dados reais
  try {
    var db = getOrCreateDb_();
    var ss = db.ss;
    var logSheet = ss.getSheetByName('AUDIT_LOG');
    
    var result = {
      eng: { last: null, user: null },
      sup: { last: null, user: null },
      history: []
    };

    // Proteção: Se a aba não existir ou estiver vazia
    if (!logSheet || logSheet.getLastRow() < 2) return result;
    
    var lastRow = logSheet.getLastRow();

    // OTIMIZAÇÃO: Lê apenas as últimas 150 linhas (suficiente para histórico recente)
    var startRow = Math.max(2, lastRow - 150);
    var numRows = lastRow - startRow + 1;
    
    // Pega os dados de uma vez só para a memória
    var data = logSheet.getRange(startRow, 1, numRows, 4).getValues();

    // Loop Reverso: Começa do fim (mais recente) para o começo (mais antigo)
    for (var i = data.length - 1; i >= 0; i--) {
      var row = data[i];
      var timestamp = row[0]; 
      var user = row[1];      
      var action = row[2];    
      var details = row[3];   

      // Filtra apenas ações de upload
      if (action === 'UPLOAD_FORECAST_XLSX' || action === 'UPLOAD_SUPPLIES') {
        
        // TRATAMENTO DE DATA (Para evitar o erro "Sem Resposta")
        var safeDateStr = "";
        if (timestamp instanceof Date) {
             safeDateStr = Utilities.formatDate(timestamp, "America/Sao_Paulo", "dd/MM/yyyy HH:mm");
        } else {
             safeDateStr = String(timestamp);
        }

        // A. Preenche a lista de Histórico (Máx 10 itens)
        if (result.history.length < 10) {
          var detObj = {};
          try { detObj = JSON.parse(details); } catch(e) { detObj = {}; }

          result.history.push({
            timestamp: safeDateStr,
            user: user,
            type: action === 'UPLOAD_FORECAST_XLSX' ? 'Engenharia' : 'Suprimentos',
            filename: detObj.filename || 'Arquivo',
            status: 'Sucesso'
          });
        }

        // B. Captura o último status da Engenharia (se ainda não achou um mais recente)
        if (action === 'UPLOAD_FORECAST_XLSX' && !result.eng.last) {
          result.eng.last = safeDateStr;
          result.eng.user = user;
        }

        // C. Captura o último status de Suprimentos (se ainda não achou um mais recente)
        if (action === 'UPLOAD_SUPPLIES' && !result.sup.last) {
          result.sup.last = safeDateStr;
          result.sup.user = user;
        }
      }
      
      // OTIMIZAÇÃO: Se já temos tudo (10 históricos + os 2 status), para de procurar
      if (result.history.length >= 10 && result.eng.last && result.sup.last) break;
    }

    // 3. GRAVA NO CACHE: Guarda o resultado pronto por 20 minutos
    try {
      cache.put(CACHE_KEY, JSON.stringify(result), 1200);
    } catch(e) {}

    return result;

  } catch (e) {
    Logger.log("ERRO FATAL: " + e.message);
    // Retorna erro amigável
    return { error: e.message, eng: {}, sup: {}, history: [] };
  }
}


/** * Salva estatísticas diárias globais (ex: UTI) na tabela PATIENTS_META com ID especial
 */
function saveDailyStats(dateStr, statsObj) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    var ss = getOrCreateDb_().ss;
    var metaSheet = ss.getSheetByName('PATIENTS_META');
    var dKey = dateKey_(dateStr);
    // Usamos um ID fixo 'STATS_SUMMARY' para diferenciar de cirurgias
    var fakeId = 'STATS_SUMMARY'; 
    var nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    var user = Session.getActiveUser().getEmail();

    var data = metaSheet.getDataRange().getValues();
    var rowIndex = -1;

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === dKey && String(data[i][2]) === fakeId) {
        rowIndex = i;
        break;
      }
    }

    var jsonStr = JSON.stringify(statsObj);

    if (rowIndex > -1) {
      metaSheet.getRange(rowIndex + 1, 4).setValue(jsonStr);
      metaSheet.getRange(rowIndex + 1, 5).setValue(nowStr);
      metaSheet.getRange(rowIndex + 1, 6).setValue(user);
    } else {
      metaSheet.appendRow([dateStr, dKey, fakeId, jsonStr, nowStr, user, nowStr]);
    }
    return { success: true };
  } catch(e) {
    throw new Error("Erro ao salvar stats: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Busca estatísticas diárias salvas
 */
function getDailyStats(dateStr) {
  try {
    var ss = getOrCreateDb_().ss;
    var metaSheet = ss.getSheetByName('PATIENTS_META');
    if (!metaSheet) return {};
    
    var dKey = dateKey_(dateStr);
    var fakeId = 'STATS_SUMMARY';
    var data = metaSheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === dKey && String(data[i][2]) === fakeId) {
        return JSON.parse(data[i][3]);
      }
    }
    return {};
  } catch(e) {
    return {};
  }
}

/**
 * Salva as notas de rodapé (Geral e Dia) específicas de um setor
 */
function saveSectorFooterNotes(dateStr, sector, generalNote, dayNote) {
  var lock = LockService.getScriptLock();
  lock.waitLock(5000);
  try {
    var ss = getOrCreateDb_().ss;
    var metaSheet = ss.getSheetByName('PATIENTS_META');
    var dKey = dateKey_(dateStr);
    var fakeId = 'FOOTER_' + sector.toUpperCase(); // ID Único por setor e dia
    
    // Garante que a aba existe (segurança)
    if (!metaSheet) return { success: false };

    var data = metaSheet.getDataRange().getValues();
    var rowIndex = -1;
    var nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    var user = Session.getActiveUser().getEmail();

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === dKey && String(data[i][2]) === fakeId) {
        rowIndex = i;
        break;
      }
    }

    var payload = { general: generalNote, day: dayNote };
    var jsonStr = JSON.stringify(payload);

    if (rowIndex > -1) {
      metaSheet.getRange(rowIndex + 1, 4).setValue(jsonStr);
      metaSheet.getRange(rowIndex + 1, 5).setValue(nowStr);
      metaSheet.getRange(rowIndex + 1, 6).setValue(user);
    } else {
      metaSheet.appendRow([dateStr, dKey, fakeId, jsonStr, nowStr, user, nowStr]);
    }
    return { success: true };
  } catch(e) {
    throw new Error("Erro ao salvar notas do setor: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Busca as notas de rodapé de um setor específico (para carregar na tela)
 */
function getSectorFooterNotes(dateStr, sector) {
  try {
    var ss = getOrCreateDb_().ss;
    var metaSheet = ss.getSheetByName('PATIENTS_META');
    var dKey = dateKey_(dateStr);
    var fakeId = 'FOOTER_' + sector.toUpperCase();
    var data = metaSheet.getDataRange().getValues();

    for (var i = 1; i < data.length; i++) {
      if (String(data[i][1]) === dKey && String(data[i][2]) === fakeId) {
        return JSON.parse(data[i][3]);
      }
    }
    return { general: '', day: '' };
  } catch(e) { return { general: '', day: '' }; }
}


function DEBUG_DASHBOARD() {
  var dados = getUploadDashboardData();
  Logger.log("RESULTADO:");
  Logger.log(JSON.stringify(dados, null, 2));
}


/**
 * =================================================================
 * SALVAMENTO EM LOTE (CORREÇÃO DE BLOQUEIO/TIMEOUT)
 * =================================================================
 * Recebe todos os dados da tela de Pacientes de uma vez e salva em uma única transação.
 */
function savePatientsPageBatch(dateStr, payload, viewMode) {
  var lock = LockService.getScriptLock();
  // Aumentamos o tempo de espera para 30s para garantir que não falhe em fila
  lock.waitLock(30000); 

  try {
    var db = getOrCreateDb_();
    var ss = db.ss;
    
    // 1. Salvar Nota Geral (Propriedades)
    if (payload.genNote !== undefined) {
       PropertiesService.getScriptProperties().setProperty('GENERAL_NOTE', payload.genNote);
    }

    // 2. Salvar Nota do Dia (Aba DAY_NOTES)
    if (payload.dayNote !== undefined) {
       var dayNotesSheet = ss.getSheetByName(DAY_NOTES_SHEET_NAME);
       if (!dayNotesSheet) { dayNotesSheet = ss.insertSheet(DAY_NOTES_SHEET_NAME); ensureDayNotesHeader_(dayNotesSheet); }
       // Reutiliza lógica interna sem criar novo lock/instância
       upsertDayNoteInternal_(dayNotesSheet, dateStr, payload.dayNote);
    }

    // 3. Salvar Metadados (Aba PATIENTS_META)
    // Aqui consolidamos Stats, Footer e Cirurgias em uma única passada na planilha
    var metaSheet = ss.getSheetByName('PATIENTS_META');
    if (!metaSheet) {
      metaSheet = ss.insertSheet('PATIENTS_META');
      metaSheet.appendRow(["Date", "DateKey", "SurgeryId", "DataJSON", "UpdatedAt", "UpdatedBy", "CreatedAt"]);
    }

    var dKey = dateKey_(dateStr);
    var nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
    var user = Session.getActiveUser().getEmail();

    // Prepara lista de objetos para salvar
    var objectsToSave = [];

    // 3a. Estatísticas do Centro Cirúrgico
    if (payload.statsCC) {
      objectsToSave.push({ id: 'STATS_SUMMARY', data: payload.statsCC, merge: false }); // Stats substitui o objeto inteiro
    }

    // 3b. Rodapé do Setor
    if (payload.sectorFooter) {
      objectsToSave.push({ id: 'FOOTER_' + viewMode.toUpperCase(), data: payload.sectorFooter, merge: false });
    }

    // 3c. Dados das Cirurgias (Cards)
    if (payload.updatesMap) {
       var namespaceMap = {
        'EngClinica': 'engenharia', 'Suprimentos': 'suprimentos', 'CME': 'cme',
        'CentroCirurgico': 'cc', 'Agendamento': 'agendamento'
       };
       var namespace = namespaceMap[viewMode] || viewMode.toLowerCase();
       
       for (var sId in payload.updatesMap) {
         // Para cirurgias, precisamos fazer MERGE no JSON (não apagar o que outros setores fizeram)
         objectsToSave.push({ id: sId, data: payload.updatesMap[sId], merge: true, namespace: namespace });
       }
    }

    // --- ESCRITA OTIMIZADA EM MASSA ---
    var allData = metaSheet.getDataRange().getValues();
    var rowMap = {}; // Mapa: ID -> Índice da Linha
    
    for (var i = 1; i < allData.length; i++) {
      if (String(allData[i][1]) === dKey) {
        rowMap[String(allData[i][2])] = i;
      }
    }

    var newRows = [];
    var changesMade = false;

    // === LISTA DE CHAVES COMPARTILHADAS (GLOBAL) ===
    var SHARED_KEYS = [
      'isRobotica', 
      'isHibrida', 
      'isLatex', 
      'isLocacao',
      'isCercar', 
      'isSemFormulario', 
      'isMatConsig', 
      'txtMatConsig'
    ];

    objectsToSave.forEach(function(item) {
       var rowIndex = rowMap[item.id];
       var jsonToSave = {};

       if (rowIndex !== undefined) {
          // Registro existe: Lê, atualiza e marca para gravar
          var currentJson = {};
          try { currentJson = JSON.parse(allData[rowIndex][3]); } catch(e){}
          
          if (item.merge) {
             if (!currentJson['geral']) currentJson['geral'] = {};
             if (!currentJson[item.namespace]) currentJson[item.namespace] = {};
             
             // Iteramos propriedade por propriedade pois o frontend envia ATUALIZAÇÕES PARCIAIS (apenas .is-dirty).
             // Uma substituição total (currentJson[ns] = item.data) apagaria campos não modificados (ex: obsGeral).
             for (var key in item.data) {
                if (item.data.hasOwnProperty(key)) {
                   if (SHARED_KEYS.indexOf(key) > -1) {
                      currentJson['geral'][key] = item.data[key];
                   } else {
                      currentJson[item.namespace][key] = item.data[key];
                   }
                }
             }

             // BROADCAST: Copia as chaves compartilhadas do 'geral' para TODOS os namespaces locais.
             // Isso previne que valores velhos/stale nos namespaces locais sobrescrevam o 'geral' durante o merge do frontend.
             for (var ns in currentJson) {
                 if (ns !== 'geral' && typeof currentJson[ns] === 'object' && currentJson[ns] !== null) {
                     for (var j = 0; j < SHARED_KEYS.length; j++) {
                         var keyToBroadcast = SHARED_KEYS[j];
                         if (currentJson['geral'].hasOwnProperty(keyToBroadcast)) {
                             currentJson[ns][keyToBroadcast] = currentJson['geral'][keyToBroadcast];
                         }
                     }
                 }
             }
             
             jsonToSave = currentJson;
          } else {
             jsonToSave = item.data;
          }
          
          // Atualiza na matriz em memória
          allData[rowIndex][3] = JSON.stringify(jsonToSave);
          allData[rowIndex][4] = nowStr;
          allData[rowIndex][5] = user;
          changesMade = true;

       } else {
          // Registro novo: Prepara linha para append
          if (item.merge) {
             var wrapper = { 'geral': {}, [item.namespace]: {} };
             
             for (var key in item.data) {
                if (item.data.hasOwnProperty(key)) {
                   if (SHARED_KEYS.indexOf(key) > -1) {
                      wrapper['geral'][key] = item.data[key];
                   } else {
                      wrapper[item.namespace][key] = item.data[key];
                   }
                }
             }

             // Broadcast inicial (caso existam múltiplos namespaces no futuro, mas aqui é novo)
             for (var j = 0; j < SHARED_KEYS.length; j++) {
                 var keyToBroadcast = SHARED_KEYS[j];
                 if (wrapper['geral'].hasOwnProperty(keyToBroadcast)) {
                     wrapper[item.namespace][keyToBroadcast] = wrapper['geral'][keyToBroadcast];
                 }
             }
             
             jsonToSave = wrapper;
          } else {
             jsonToSave = item.data;
          }
          newRows.push([dateStr, dKey, item.id, JSON.stringify(jsonToSave), nowStr, user, nowStr]);
       }
    });

    // Grava as atualizações de uma vez
    if (changesMade) {
       metaSheet.getRange(1, 1, allData.length, allData[0].length).setValues(allData);
    }

    // Grava novos registros de uma vez
    if (newRows.length > 0) {
       metaSheet.getRange(metaSheet.getLastRow() + 1, 1, newRows.length, 7).setValues(newRows);
    }
    
    // Força o Flush para garantir que salvou
    SpreadsheetApp.flush();
    
    return { success: true };

  } catch (e) {
    Logger.log("Erro no Batch Save: " + e.message);
    throw new Error("Falha no salvamento em lote: " + e.message);
  } finally {
    lock.releaseLock();
  }
}

// --- FUNÇÃO AUXILIAR INTERNA (SEM LOCK) PARA REUSO ---
function upsertDayNoteInternal_(sheet, date, note) {
   var data = sheet.getDataRange().getValues();
   var dKey = dateKey_(date);
   var nowStr = Utilities.formatDate(new Date(), TIMEZONE, "yyyy-MM-dd HH:mm:ss");
   
   for (var i = 1; i < data.length; i++) {
     if (toKeyString_(data[i][1]) === dKey) {
        if (String(data[i][2]) !== note) {
           sheet.getRange(i + 1, 1).setValue(date);
           sheet.getRange(i + 1, 3).setValue(note);
           sheet.getRange(i + 1, 4).setValue(nowStr);
        }
        return;
     }
   }
   sheet.appendRow([date, dKey, note, nowStr]);
}









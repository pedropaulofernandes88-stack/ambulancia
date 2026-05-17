/**
 * SISTEMA ONLINE DE AMBULÂNCIAS - PENÁPOLIS-SP
 * ================================================
 * Cole TODO este conteúdo no Google Apps Script:
 *   Google Sheets > Extensões > Apps Script > (apagar tudo) > colar > salvar
 *
 * PRIMEIRO USO: Execute a função setupSpreadsheet() uma vez para criar as abas.
 *   No editor: selecione "setupSpreadsheet" no seletor de função > clique ▶ Executar
 *
 * DEPOIS: Implantar > Nova implantação > App da Web
 *   - Executar como: EU (sua conta Google)
 *   - Quem pode acessar: QUALQUER PESSOA (obrigatório para CORS funcionar)
 *   - Autorizar permissões > Copiar a URL gerada > colar no sistema
 */

// ==========================================
// SETUP INICIAL — RODAR APENAS UMA VEZ
// ==========================================

/**
 * Cria todas as abas necessárias com cabeçalhos corretos.
 * Execute esta função UMA VEZ logo após colar o código.
 * Seletor de função (topo do editor) → "setupSpreadsheet" → ▶ Executar
 */
function setupSpreadsheet() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();

  var schema = {
    "Escala": [
      "ID", "Status", "Data", "Horário", "Motorista", "Veículo",
      "Destino", "Tipo Viagem", "Pacientes", "Horas Prev.", "KM Saída", "Observações"
    ],
    "Pacientes": [
      "ID", "Nome Completo", "Status", "Tratamento",
      "Telefone 1", "Telefone 2", "Endereço", "Bairro", "Cidade",
      "Vaga", "Necessidade Especial", "Observações"
    ],
    "Frota": [
      "ID", "Modelo", "Placa", "Capacidade", "Descrição", "Status",
      "Local", "Última Movimentação", "Oficina Atual",
      "KM Atual", "Próx. Revisão (KM)", "Observações"
    ],
    "Motoristas": [
      "ID", "Nome Completo", "Telefone", "CPF", "Categoria CNH",
      "Vencimento CNH", "Status", "Início Férias/Afast.",
      "Fim Férias/Afast.", "Observações"
    ],
    "Manutencao": [
      "ID", "Prefixo", "Veículo", "Descrição", "Tipo",
      "Oficina", "Entrada", "Saída", "Custo", "Status"
    ],
    "Config": [
      "ID", "Chave", "Valor"
    ],
    "Usuarios": [
      "usuario", "senha", "nome", "permissao"
    ]
  };

  var dadosIniciais = {
    "Config": [
      [1, "Destino", "ARAÇATUBA"],
      [2, "Destino", "PROMISSÃO"],
      [3, "Destino", "RIO PRETO"],
      [4, "Destino", "LINS"],
      [5, "Destino", "BARRETOS"],
      [6, "Destino", "BAURU"],
      [7, "Oficina", "Própria"],
      [8, "Oficina", "JVD"],
      [9, "Oficina", "DAKAR"],
      [10, "Oficina", "EMACAR"],
      [11, "Oficina", "JOAT"],
      [12, "TipoTratamento", "Hemodiálise SEG-QUA-SEX"],
      [13, "TipoTratamento", "Hemodiálise TER-QUI-SAB"],
      [14, "TipoTratamento", "AME"],
      [15, "TipoTratamento", "Quimioterapia"],
      [16, "TipoTratamento", "Radioterapia"],
      [17, "TipoTratamento", "Consulta"],
      [18, "TipoTratamento", "Fisioterapia"],
      [19, "TipoTratamento", "CTO"],
      [20, "TipoTratamento", "Ortopedia"],
      [21, "TipoTratamento", "Neurologia"],
      [22, "Localidade", "Garagem Central"],
      [23, "Localidade", "Garagem Floresta"],
      [24, "Localidade", "PAS Cidade Jardim"],
      [25, "Localidade", "UBS Pereirinha"]
    ],
    "Usuarios": [
      ["admin", "admin123", "Pedro Administrador", "admin"],
      ["operador", "op123", "Operador de Plantão", "operador"],
      ["consulta", "ver123", "Motorista / Consulta", "consulta"]
    ]
  };

  var existentes = ss.getSheets().map(function(s) { return s.getName(); });

  for (var nome in schema) {
    var sheet;
    if (existentes.indexOf(nome) === -1) {
      sheet = ss.insertSheet(nome);
    } else {
      sheet = ss.getSheetByName(nome);
      // Só adiciona cabeçalho se a aba estiver vazia
      if (sheet.getLastRow() > 0) {
        Logger.log("Aba '" + nome + "' já tem dados — pulando.");
        continue;
      }
    }

    var headers = schema[nome];
    sheet.getRange(1, 1, 1, headers.length).setValues([headers]);
    sheet.getRange(1, 1, 1, headers.length)
      .setBackground("#1e3a8a")
      .setFontColor("#ffffff")
      .setFontWeight("bold");
    sheet.setFrozenRows(1);

    if (dadosIniciais[nome]) {
      var rows = dadosIniciais[nome];
      sheet.getRange(2, 1, rows.length, headers.length).setValues(rows);
    }

    Logger.log("Aba '" + nome + "' criada com sucesso.");
  }

  // Remove a aba padrão "Plan1" / "Sheet1" se existir e estiver vazia
  ["Plan1", "Sheet1", "Página1"].forEach(function(nomePadrao) {
    var s = ss.getSheetByName(nomePadrao);
    if (s && s.getLastRow() === 0) {
      ss.deleteSheet(s);
    }
  });

  SpreadsheetApp.getUi().alert(
    "✅ Planilha configurada com sucesso!\n\n" +
    "Abas criadas: Escala, Pacientes, Frota, Motoristas, Manutencao, Config, Usuarios\n\n" +
    "Próximo passo: clique em Implantar > Nova implantação > App da Web\n" +
    "Defina 'Quem pode acessar' como 'Qualquer pessoa' e clique em Implantar."
  );
}

// ==========================================
// CONFIGURAÇÕES E PONTO DE ENTRADA DO API
// ==========================================

function doPost(e) {
  var output = { success: false, message: "Requisição inválida." };

  try {
    var postData;
    if (e.postData && e.postData.contents) {
      postData = JSON.parse(e.postData.contents);
    } else {
      postData = e.parameter;
    }

    var action = postData.action;
    var username = postData.username;
    var password = postData.password;

    var authResult = authenticateUser(username, password);
    if (!authResult.success) {
      return responseJSON({ success: false, message: "Acesso não autorizado: Usuário ou senha incorretos." });
    }

    var userRole = authResult.permissao;
    var userFullName = authResult.nome;

    switch(action) {
      case "login":
        output = {
          success: true,
          message: "Autenticação realizada com sucesso.",
          user: {
            username: username,
            nome: userFullName,
            permissao: userRole
          }
        };
        break;

      case "readAll":
        output = {
          success: true,
          escala: readSheetData("Escala"),
          pacientes: readSheetData("Pacientes"),
          frota: readSheetData("Frota"),
          motoristas: readSheetData("Motoristas"),
          manutencao: readSheetData("Manutencao"),
          config: readSheetData("Config")
        };
        break;

      case "writeRow":
        if (userRole !== "admin" && userRole !== "operador") {
          output = { success: false, message: "Erro: Você não tem permissão para gravar dados." };
          break;
        }
        output = writeRowData(postData.sheetName, postData.rowData);
        break;

      case "deleteRow":
        if (userRole !== "admin") {
          output = { success: false, message: "Erro: Apenas administradores podem excluir registros." };
          break;
        }
        output = deleteRowData(postData.sheetName, postData.rowId);
        break;

      case "clearSheet":
        if (userRole !== "admin") {
          output = { success: false, message: "Erro: Apenas administradores podem limpar abas." };
          break;
        }
        output = clearSheetData(postData.sheetName, postData.headers);
        break;

      default:
        output = { success: false, message: "Ação '" + action + "' não reconhecida pelo servidor." };
    }

  } catch(err) {
    output = { success: false, message: "Erro no servidor: " + err.toString() };
  }

  return responseJSON(output);
}

// GET simples para verificar se a API está online (usado pelo botão "Testar Conexão")
function doGet(_e) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var abas = ss.getSheets().map(function(s) { return s.getName(); });
  return responseJSON({
    success: true,
    message: "API do Sistema de Ambulâncias de Penápolis está ONLINE!",
    versao: "2.1",
    abas: abas,
    timestamp: new Date().toISOString()
  });
}

// ==========================================
// FUNÇÕES AUXILIARES DE BANCO DE DADOS
// ==========================================

// CORS é gerenciado automaticamente pelo Google para Web Apps com acesso "Qualquer Pessoa"
function responseJSON(data) {
  return ContentService.createTextOutput(JSON.stringify(data))
    .setMimeType(ContentService.MimeType.JSON);
}

function authenticateUser(username, password) {
  if (!username || !password) {
    return { success: false };
  }

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName("Usuarios");
  if (!sheet) {
    if (username === "admin" && password === "admin123") {
      return { success: true, nome: "Admin Provisório", permissao: "admin" };
    }
    return { success: false };
  }

  var data = sheet.getDataRange().getValues();
  for (var i = 1; i < data.length; i++) {
    var dbUser = String(data[i][0]).trim().toLowerCase();
    var dbPass = String(data[i][1]).trim();
    if (dbUser === String(username).trim().toLowerCase() && dbPass === String(password).trim()) {
      return {
        success: true,
        nome: data[i][2],
        permissao: data[i][3]
      };
    }
  }

  return { success: false };
}

function readSheetData(sheetName) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return [];

  var data = sheet.getDataRange().getValues();
  if (data.length <= 1) return [];

  var headers = data[0];
  var rows = [];

  for (var r = 1; r < data.length; r++) {
    var rowData = {};
    rowData["_rowNum"] = r + 1;

    for (var c = 0; c < headers.length; c++) {
      var headerName = headers[c];
      var val = data[r][c];

      if (val instanceof Date) {
        // Detect time-only values (stored as fractions of day 0 = 1899-12-30 in Sheets)
        var y = val.getFullYear();
        if (y <= 1899) {
          rowData[headerName] = Utilities.formatDate(val, Session.getScriptTimeZone(), "HH:mm");
        } else {
          rowData[headerName] = Utilities.formatDate(val, Session.getScriptTimeZone(), "yyyy-MM-dd");
        }
      } else {
        rowData[headerName] = val;
      }
    }
    rows.push(rowData);
  }

  return rows;
}

function writeRowData(sheetName, rowData) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { success: false, message: "Aba '" + sheetName + "' não encontrada no Google Sheets." };

  var headers = sheet.getDataRange().getValues()[0];
  var values = [];

  for (var c = 0; c < headers.length; c++) {
    var headerName = headers[c];
    var val = rowData[headerName];

    if (val === undefined || val === null) {
      val = "";
    }

    if (typeof val === "string" && val.match(/^\d{4}-\d{2}-\d{2}$/)) {
      var parts = val.split("-");
      val = new Date(parseInt(parts[0]), parseInt(parts[1]) - 1, parseInt(parts[2]));
    }

    values.push(val);
  }

  if (rowData._rowNum) {
    var targetRow = parseInt(rowData._rowNum);
    sheet.getRange(targetRow, 1, 1, headers.length).setValues([values]);
    return { success: true, message: "Registro atualizado.", _rowNum: targetRow };
  } else {
    var nextRow = sheet.getLastRow() + 1;

    if (headers[0].toLowerCase() === "id" && (!rowData["ID"] || rowData["ID"] === "")) {
      var lastId = 0;
      if (sheet.getLastRow() > 1) {
        var lastCellVal = sheet.getRange(sheet.getLastRow(), 1).getValue();
        lastId = parseInt(lastCellVal) || 0;
      }
      values[0] = lastId + 1;
    }

    sheet.getRange(nextRow, 1, 1, headers.length).setValues([values]);
    return { success: true, message: "Novo registro salvo.", _rowNum: nextRow, newId: values[0] };
  }
}

function deleteRowData(sheetName, rowId) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { success: false, message: "Aba '" + sheetName + "' não encontrada." };

  var data = sheet.getDataRange().getValues();
  var targetRowIndex = -1;

  for (var r = 1; r < data.length; r++) {
    if (String(data[r][0]) === String(rowId)) {
      targetRowIndex = r + 1;
      break;
    }
  }

  if (targetRowIndex === -1) {
    return { success: false, message: "Registro com ID '" + rowId + "' não localizado." };
  }

  var headers = data[0];
  var statusColIndex = headers.indexOf("Status");

  if (statusColIndex !== -1 && sheetName !== "Escala" && sheetName !== "Manutencao") {
    sheet.getRange(targetRowIndex, statusColIndex + 1).setValue("Inativo");
    return { success: true, message: "Registro marcado como 'Inativo'." };
  } else {
    sheet.deleteRow(targetRowIndex);
    return { success: true, message: "Registro excluído permanentemente." };
  }
}

// Clear all data rows and optionally reset headers for a sheet
function clearSheetData(sheetName, newHeaders) {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sheet = ss.getSheetByName(sheetName);
  if (!sheet) return { success: false, message: "Aba '" + sheetName + "' não encontrada." };

  var lastRow = sheet.getLastRow();
  if (lastRow > 1) {
    sheet.deleteRows(2, lastRow - 1);
  }

  if (newHeaders && newHeaders.length > 0) {
    // Expand columns if needed
    var lastCol = sheet.getLastColumn();
    if (newHeaders.length > lastCol) {
      sheet.insertColumnsAfter(lastCol, newHeaders.length - lastCol);
    }
    var headerRange = sheet.getRange(1, 1, 1, newHeaders.length);
    headerRange.setValues([newHeaders]);
    headerRange.setBackground("#1e3a8a")
               .setFontColor("#ffffff")
               .setFontWeight("bold");
    // Clear any extra columns beyond the new headers
    if (lastCol > newHeaders.length) {
      sheet.deleteColumns(newHeaders.length + 1, lastCol - newHeaders.length);
    }
  }

  return { success: true, message: "Aba '" + sheetName + "' limpa com sucesso." };
}

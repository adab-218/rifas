// ID da sua planilha Google Sheets. Substitua pelo ID real da sua planilha.
const SPREADSHEET_ID = '1WvHfivs9JnwuxlBAOMwDoSsyB4eTjKZuOrR1mACOkqA'; 
const FOLDER_COMPROVANTES_ID = '17XHiVuwSGxL7Kbzge4HrZezEZnVb_E3y'; // Crie uma pasta no Google Drive para comprovantes e coloque o ID aqui

// Função principal para servir o HTML
function doGet(e) {
  // Retorna o conteúdo do arquivo index.html
  return HtmlService.createTemplateFromFile('index')
      .evaluate()
      .setTitle('Sistema de Rifas Digitais')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL); // Permite embedar em iframes
}

/**
 * Inclui um arquivo HTML no template.
 * Usado em index.html para incluir CSS/JS separados.
 */
function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
}

/**
 * Retorna os dados de uma aba específica da planilha.
 * @param {string} sheetName O nome da aba (sheet) na planilha.
 * @return {Array<Object>} Um array de objetos, onde cada objeto representa uma linha.
 */
function getSheetData(sheetName) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Aba "${sheetName}" não encontrada.`);
  }
  const range = sheet.getDataRange();
  const values = range.getValues();
  if (values.length === 0) return [];

  const headers = values[0];
  const data = [];
  for (let i = 1; i < values.length; i++) {
    const row = values[i];
    const rowObject = {};
    headers.forEach((header, index) => {
      rowObject[header] = row[index];
    });
    data.push(rowObject);
  }
  return data;
}

/**
 * Adiciona uma nova linha a uma aba da planilha.
 * @param {string} sheetName O nome da aba (sheet).
 * @param {Object} rowData O objeto com os dados da linha.
 */
function appendRowToSheet(sheetName, rowData) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Aba "${sheetName}" não encontrada.`);
  }
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const newRow = headers.map(header => rowData[header] !== undefined ? rowData[header] : '');
  sheet.appendRow(newRow);
}

/**
 * Atualiza uma linha existente em uma aba da planilha.
 * @param {string} sheetName O nome da aba (sheet).
 * @param {string} idColumnName O nome da coluna que contém o ID único.
 * @param {string} idValue O valor do ID para encontrar a linha.
 * @param {Object} updatedData O objeto com os dados a serem atualizados.
 */
function updateRowInSheet(sheetName, idColumnName, idValue, updatedData) {
  const ss = SpreadsheetApp.openById(SPREADSHEET_ID);
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet) {
    throw new Error(`Aba "${sheetName}" não encontrada.`);
  }
  const range = sheet.getDataRange();
  const values = range.getValues();
  const headers = values[0];
  const idColumnIndex = headers.indexOf(idColumnName);

  if (idColumnIndex === -1) {
    throw new Error(`Coluna de ID "${idColumnName}" não encontrada na aba "${sheetName}".`);
  }

  for (let i = 1; i < values.length; i++) {
    if (values[i][idColumnIndex] == idValue) { // Comparação flexível para números/strings
      const rowToUpdate = values[i];
      for (const key in updatedData) {
        const headerIndex = headers.indexOf(key);
        if (headerIndex !== -1) {
          rowToUpdate[headerIndex] = updatedData[key];
        }
      }
      sheet.getRange(i + 1, 1, 1, rowToUpdate.length).setValues([rowToUpdate]);
      return true;
    }
  }
  return false; // Linha não encontrada
}

/**
 * Retorna os dados de um sorteio específico e seus detalhes.
 * @param {string} sortId O ID do sorteio.
 * @return {Object} Objeto contendo sorteio, prêmio, departamento e revendedor.
 */
function getSorteioData(sortId) {
  const sorteios = getSheetData('Sorteios');
  const sorteio = sorteios.find(s => String(s.ID) === String(sortId)); // Converter para string para comparação
  
  if (!sorteio) {
    return { error: "Sorteio não encontrado." };
  }
  if (sorteio.Status === 'finalizado') {
    return { error: "Este sorteio já foi finalizado." };
  }

  const premios = getSheetData('Premios');
  const departamentos = getSheetData('Departamentos');
  const revendedores = getSheetData('Revendedores');

  // Retorna os dados do sorteio e, se existirem, os detalhes de prêmio, departamento e revendedor
  return {
    sorteio: sorteio,
    premios: premios, // Retorna todos os prêmios para o admin dashboard
    departamentos: departamentos, // Retorna todos os departamentos para o admin dashboard
    revendedores: revendedores // Retorna todos os revendedores para o admin dashboard
  };
}

/**
 * Retorna o status de todos os números para um sorteio específico.
 * @param {string} sortId O ID do sorteio.
 * @param {string} premioId O ID do prêmio (opcional, para filtrar números de um prêmio específico).
 * @return {Array<Object>} Array de objetos de números.
 */
function getNumeros(sortId) {
  const numeros = getSheetData('Numeros');
  const sorteioNumeros = numeros.filter(n => String(n.SorteioID) === String(sortId));
  return sorteioNumeros;
}

/**
 * Compra números, marcando-os como 'pendente'.
 * @param {Object} data Objeto contendo sorteioId, numeros, compradorInfo, etc.
 */
function buyNumbers(data) {
  const { sorteioId, numeros, compradorNome, compradorWhatsapp, premioId, departamentoId, revendedorId } = data;
  const now = new Date();
  const numerosSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Numeros');
  const allNumeros = getSheetData('Numeros');

  // Verificar se os números já estão ocupados
  for (const num of numeros) {
    const existingNum = allNumeros.find(n => String(n.SorteioID) === String(sorteioId) && String(n.Numero) === String(num));
    if (existingNum && existingNum.Status !== 'disponivel') {
      return { success: false, message: `O número ${num} já está ${existingNum.Status}.` };
    }
  }

  // Atualizar/Adicionar números na planilha
  const headers = numerosSheet.getRange(1, 1, 1, numerosSheet.getLastColumn()).getValues()[0];
  const values = numerosSheet.getDataRange().getValues();

  for (const num of numeros) {
    let found = false;
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][headers.indexOf('SorteioID')]) === String(sorteioId) && String(values[i][headers.indexOf('Numero')]) === String(num)) {
        // Atualiza linha existente
        values[i][headers.indexOf('Status')] = 'pendente';
        values[i][headers.indexOf('CompradorNome')] = compradorNome;
        values[i][headers.indexOf('CompradorWhatsapp')] = compradorWhatsapp;
        values[i][headers.indexOf('CompradorUserId')] = Utilities.getUuid(); // Gerar ID único para comprador
        values[i][headers.indexOf('DataCompra')] = now.toISOString();
        values[i][headers.indexOf('PremioID')] = premioId || '';
        values[i][headers.indexOf('DepartamentoID')] = departamentoId || '';
        values[i][headers.indexOf('RevendedorID')] = revendedorId || '';
        found = true;
        break;
      }
    }
    if (!found) {
      // Adiciona nova linha se o número não existe para este sorteio (caso a quantidade de números tenha sido aumentada)
      const newRowData = {
        SorteioID: sorteioId,
        Numero: num,
        Status: 'pendente',
        CompradorNome: compradorNome,
        CompradorWhatsapp: compradorWhatsapp,
        CompradorUserId: Utilities.getUuid(),
        DataCompra: now.toISOString(),
        PremioID: premioId || '',
        DepartamentoID: departamentoId || '',
        RevendedorID: revendedorId || '',
        ComprovanteURL: '',
        DataConfirmacao: '',
        ConfirmadoPor: ''
      };
      appendRowToSheet('Numeros', newRowData); // Usa a função auxiliar para adicionar
    }
  }
  // Se houver atualizações em massa, reescreva toda a range (mais performático para muitas atualizações)
  // Mas para o caso de poucos números, updateRowInSheet ou appendRowToSheet já resolvem.
  // Para uma abordagem mais robusta, considere usar batchUpdate para setValues.

  return { success: true, message: "Números marcados como pendentes." };
}

/**
 * Faz upload de um comprovante para o Google Drive e atualiza o status do número.
 * @param {Object} fileData Objeto com nome, tipo e dados base64 do arquivo.
 * @param {string} sorteioId ID do sorteio.
 * @param {number} numero O número do bilhete.
 * @param {string} compradorUserId ID do comprador.
 * @return {Object} Resultado do upload.
 */
function uploadComprovante(fileData, sorteioId, numero, compradorUserId) {
  try {
    const blob = Utilities.newBlob(Utilities.base64Decode(fileData.data), fileData.mimeType, fileData.name);
    const folder = DriveApp.getFolderById(FOLDER_COMPROVANTES_ID);
    const file = folder.createFile(blob);
    const fileUrl = file.getUrl();

    const numerosSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Numeros');
    const range = numerosSheet.getDataRange();
    const values = range.getValues();
    const headers = values[0];

    const sorteioIdColIndex = headers.indexOf('SorteioID');
    const numeroColIndex = headers.indexOf('Numero');
    const compradorUserIdColIndex = headers.indexOf('CompradorUserId');
    const statusColIndex = headers.indexOf('Status');
    const comprovanteUrlColIndex = headers.indexOf('ComprovanteURL');

    let updated = false;
    for (let i = 1; i < values.length; i++) {
      if (String(values[i][sorteioIdColIndex]) === String(sorteioId) &&
          String(values[i][numeroColIndex]) === String(numero) &&
          String(values[i][compradorUserIdColIndex]) === String(compradorUserId) &&
          values[i][statusColIndex] === 'pendente') {
        
        values[i][statusColIndex] = 'aguardando_confirmacao';
        values[i][comprovanteUrlColIndex] = fileUrl;
        numerosSheet.getRange(i + 1, 1, 1, values[i].length).setValues([values[i]]);
        updated = true;
        break;
      }
    }

    if (updated) {
      return { success: true, url: fileUrl, message: "Comprovante enviado e status atualizado." };
    } else {
      return { success: false, message: "Número não encontrado ou status incorreto para atualização." };
    }

  } catch (e) {
    Logger.log(e.toString());
    return { success: false, message: `Erro ao fazer upload do comprovante: ${e.message}` };
  }
}

/**
 * Funções para o Painel Administrativo
 */

/**
 * Realiza o login do administrador.
 * @param {string} email O email do administrador.
 * @param {string} password A senha do administrador.
 * @return {Object} Objeto com sucesso/erro e mensagem.
 */
function adminLogin(email, password) {
  const adminUsers = getSheetData('AdminUsers');
  const admin = adminUsers.find(u => u.Email === email && u.Password === password); // Em produção, use senhas hash
  if (admin) {
    return { success: true, message: "Login bem-sucedido!" };
  } else {
    return { success: false, message: "Credenciais inválidas." };
  }
}

/**
 * Retorna todos os dados para o painel administrativo.
 */
function getAdminDashboardData() {
  const sorteios = getSheetData('Sorteios') || [];
  const premios = getSheetData('Premios') || [];
  const departamentos = getSheetData('Departamentos') || [];
  const revendedores = getSheetData('Revendedores') || [];
  const numeros = getSheetData('Numeros') || [];

  const pagamentosPendentes = Array.isArray(numeros) ? numeros.filter(n => n.Status === 'aguardando_confirmacao').map(n => {
    const sorteio = sorteios.find(s => String(s.ID) === String(n.SorteioID));
    return {
      ...n,
      sorteioNome: sorteio ? sorteio.Nome : 'Sorteio Desconhecido'
    };
  }) : [];

  return {
    sorteios: Array.isArray(sorteios) ? sorteios : [],
    premios: Array.isArray(premios) ? premios : [],
    departamentos: Array.isArray(departamentos) ? departamentos : [],
    revendedores: Array.isArray(revendedores) ? revendedores : [],
    pagamentosPendentes: pagamentosPendentes
  };
}

/**
 * Adiciona um novo sorteio.
 * @param {Object} sorteioData Dados do novo sorteio.
 */
function addSorteio(sorteioData) {
  const newId = Utilities.getUuid(); // Gerar um ID único
  const now = new Date().toISOString();
  const dataToSave = {
    ID: newId,
    ...sorteioData,
    CreatedAt: now,
    CreatedBy: 'admin' // Em um sistema real, seria o ID do admin logado
  };
  appendRowToSheet('Sorteios', dataToSave);

  // Inicializa os números do sorteio como disponíveis
  const numerosSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Numeros');
  const headers = numerosSheet.getRange(1, 1, 1, numerosSheet.getLastColumn()).getValues()[0];
  const newNumbers = [];
  for (let i = 1; i <= sorteioData.QuantidadeNumeros; i++) {
    const row = headers.map(header => {
      if (header === 'SorteioID') return newId;
      if (header === 'Numero') return i;
      if (header === 'Status') return 'disponivel';
      return ''; // Outras colunas vazias
    });
    newNumbers.push(row);
  }
  if (newNumbers.length > 0) {
    numerosSheet.getRange(numerosSheet.getLastRow() + 1, 1, newNumbers.length, newNumbers[0].length).setValues(newNumbers);
  }

  return { success: true, message: "Sorteio adicionado com sucesso!", id: newId };
}

/**
 * Atualiza um sorteio existente.
 * @param {string} id ID do sorteio.
 * @param {Object} updatedData Dados a serem atualizados.
 */
function updateSorteio(id, updatedData) {
  const success = updateRowInSheet('Sorteios', 'ID', id, updatedData);

  // Se a quantidade de números for aumentada, adicionar novos números ao sub-documento
  if (updatedData.QuantidadeNumeros) {
    const currentSorteios = getSheetData('Sorteios');
    const oldSorteio = currentSorteios.find(s => String(s.ID) === String(id));
    if (oldSorteio && updatedData.QuantidadeNumeros > oldSorteio.QuantidadeNumeros) {
      const numerosSheet = SpreadsheetApp.openById(SPREADSHEET_ID).getSheetByName('Numeros');
      const headers = numerosSheet.getRange(1, 1, 1, numerosSheet.getLastColumn()).getValues()[0];
      const newNumbers = [];
      for (let i = oldSorteio.QuantidadeNumeros + 1; i <= updatedData.QuantidadeNumeros; i++) {
        const row = headers.map(header => {
          if (header === 'SorteioID') return id;
          if (header === 'Numero') return i;
          if (header === 'Status') return 'disponivel';
          return '';
        });
        newNumbers.push(row);
      }
      if (newNumbers.length > 0) {
        numerosSheet.getRange(numerosSheet.getLastRow() + 1, 1, newNumbers.length, newNumbers[0].length).setValues(newNumbers);
      }
    }
  }

  return { success: success, message: success ? "Sorteio atualizado com sucesso!" : "Sorteio não encontrado." };
}

/**
 * Adiciona um novo prêmio.
 * @param {Object} premioData Dados do novo prêmio.
 */
function addPremio(premioData) {
  const newId = Utilities.getUuid();
  const now = new Date().toISOString();
  const dataToSave = {
    ID: newId,
    ...premioData,
    CreatedAt: now,
    CreatedBy: 'admin'
  };
  appendRowToSheet('Premios', dataToSave);
  return { success: true, message: "Prêmio adicionado com sucesso!", id: newId };
}

/**
 * Adiciona um novo departamento.
 * @param {Object} departamentoData Dados do novo departamento.
 */
function addDepartamento(departamentoData) {
  const newId = Utilities.getUuid();
  const now = new Date().toISOString();
  const dataToSave = {
    ID: newId,
    ...departamentoData,
    CreatedAt: now,
    CreatedBy: 'admin'
  };
  appendRowToSheet('Departamentos', dataToSave);
  return { success: true, message: "Departamento adicionado com sucesso!", id: newId };
}

/**
 * Adiciona um novo revendedor.
 * @param {Object} revendedorData Dados do novo revendedor.
 */
function addRevendedor(revendedorData) {
  const newId = Utilities.getUuid();
  const now = new Date().toISOString();
  const dataToSave = {
    ID: newId,
    ...revendedorData,
    CreatedAt: now,
    CreatedBy: 'admin'
  };
  appendRowToSheet('Revendedores', dataToSave);
  return { success: true, message: "Revendedor adicionado com sucesso!", id: newId };
}

/**
 * Confirma o pagamento de um número.
 * @param {string} sorteioId ID do sorteio.
 * @param {number} numero O número do bilhete.
 */
function confirmPayment(sorteioId, numero) {
  const now = new Date().toISOString();
  const success = updateRowInSheet('Numeros', 'Numero', numero, {
    SorteioID: sorteioId, // Necessário para garantir que estamos atualizando o número certo no sorteio certo
    Status: 'vendido',
    DataConfirmacao: now,
    ConfirmadoPor: 'admin' // Em um sistema real, seria o ID do admin logado
  });
  return { success: success, message: success ? "Pagamento confirmado!" : "Número não encontrado ou status incorreto." };
}

/**
 * Rejeita o pagamento de um número.
 * @param {string} sorteioId ID do sorteio.
 * @param {number} numero O número do bilhete.
 */
function rejectPayment(sorteioId, numero) {
  const success = updateRowInSheet('Numeros', 'Numero', numero, {
    SorteioID: sorteioId, // Necessário para garantir que estamos atualizando o número certo no sorteio certo
    Status: 'disponivel',
    CompradorNome: '',
    CompradorWhatsapp: '',
    CompradorUserId: '',
    DataCompra: '',
    PremioID: '',
    DepartamentoID: '',
    RevendedorID: '',
    ComprovanteURL: '',
    DataConfirmacao: '',
    ConfirmadoPor: ''
  });
  return { success: success, message: success ? "Pagamento rejeitado. Número disponível novamente." : "Número não encontrado ou status incorreto." };
}

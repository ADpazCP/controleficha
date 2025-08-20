// ==========================================================
// FUNÇÕES DE SERVIÇO (BACKEND)
// ==========================================================

// Função que serve a página web correta com base no URL.
function doGet(e) {
  var parametro = e.parameter.pagina;
  
  if (parametro === "painel") {
    return HtmlService.createHtmlOutputFromFile('Painel').setTitle('Painel de Chamadas');
  } else if (parametro === "atendente") {
    return HtmlService.createHtmlOutputFromFile('Atendente').setTitle('Painel do Atendente');
  } else {
    return HtmlService.createHtmlOutputFromFile('Index').setTitle('Gerar Ficha');
  }
}

// Esta função gera uma nova ficha e a adiciona na planilha.
// Ela retorna um objeto com todos os dados da ficha gerada.
function gerarFicha(servico, prefixo) {
  
  var planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Fichas');
  if (!planilha) {
    throw new Error('A aba "Fichas" não foi encontrada. Por favor, verifique o nome da aba.');
  }

  var ultimaLinha = planilha.getLastRow();
  var proximoNumero = 1;
  
  if (ultimaLinha > 1) {
    var dados = planilha.getRange(2, 1, ultimaLinha - 1, 1).getValues();
    var numeros = dados.map(function(linha) {
      if (linha[0].startsWith(prefixo)) {
        return parseInt(linha[0].replace(prefixo, ''));
      }
      return 0;
    });
    var ultimoNumero = Math.max(...numeros);
    proximoNumero = ultimoNumero + 1;
  }
  
  var numeroFormatado = ("000" + proximoNumero).slice(-3);
  var idFicha = prefixo + numeroFormatado;
  
  var dataChegada = new Date();
  
  planilha.appendRow([idFicha, servico, dataChegada, "Em espera", ""]);
  
  var dataFormatada = Utilities.formatDate(dataChegada, Session.getScriptTimeZone(), "dd/MM/yyyy HH:mm'h'");
  
  var guicheParaImpressao;
  if (servico === 'Atendimento Geral') {
    guicheParaImpressao = 'GUICHÊ 1';
  } else if (servico === 'Pagamento') {
    guicheParaImpressao = 'GUICHÊ 2';
  } else if (servico === 'Gerência') {
    guicheParaImpressao = 'GUICHÊ 3';
  } else {
    guicheParaImpressao = 'GUICHÊ --';
  }

  return {
    id: idFicha,
    servico: servico,
    guiche: guicheParaImpressao,
    dataHora: dataFormatada
  };
}

// Retorna as últimas fichas chamadas para o painel de exibição.
function obterUltimasFichas() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Fichas');
  if (!planilha) {
    throw new Error('A aba "Fichas" não foi encontrada.');
  }
  var ultimaLinha = planilha.getLastRow();
  
  if (ultimaLinha <= 1) {
    return [];
  }
  
  var dados = planilha.getRange(2, 1, ultimaLinha - 1, 5).getValues();
  var fichasChamadas = dados.filter(function(linha) {
    return linha[3] === "Em atendimento" || linha[3] === "Atendido";
  });
  
  var resultados = fichasChamadas.map(function(linha) {
    return {
      id: linha[0],
      servico: linha[1],
      guiche: linha[4]
    };
  }).reverse();
  
  return resultados.slice(0, 5);
}

// Obtém a próxima ficha "Em espera" para qualquer serviço.
function obterProximaFicha() {
  var planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Fichas');
  var dados = planilha.getDataRange().getValues();
  
  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    if (linha[3] === "Em espera") {
      return {
        id: linha[0],
        servico: linha[1]
      };
    }
  }
  return null;
}
  
function chamarFicha(servico, guiche) {
  var planilha = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Fichas');
  var dados = planilha.getDataRange().getValues();

  for (var i = 1; i < dados.length; i++) {
    var linha = dados[i];
    if (linha[1] === servico && linha[3] === "Em espera") {
      planilha.getRange(i + 1, 4).setValue("Em atendimento");
      planilha.getRange(i + 1, 5).setValue(guiche);
      return linha[0];
    }
  }
  return null;
}
// Área de configuração global

/** @const {string} ID da pasta onde os relatórios serão salvos. */
const PASTA_RELATORIOS_ID = "1OYL-IoAzit_P4QIRiHHBvIPJwBGN2CLb";
 
/** @const {string} ID do arquivo modelo do Google Docs que será copiado. */
const MODELO_RELATORIO_ID = "1AQnj1KSeGUiUxYWwRdOKz4KJ1SxIyo6xaQQuU_b9oLQ";

/** @const {string} ID da planilha principal que contém todas as abas das casas. */
const PLANILHA_CONTAS_ID = "1YoIlsG_GILpZCiRR-1Bbs-yNcBGoEk1woLAt67frMW5G_wlHL3tpP470293h8";

/** @const {number} O índice da coluna onde o dia '1' de Janeiro começa (Coluna A=0, B=1...). */
const INDICE_COLUNA_INICIAL = 21; // Ajustado para Coluna V

/** @const {number} Número padrão de vagas por casa. */
const TOTAL_VAGAS_POR_CASA = 12;

 const planilha = SpreadsheetApp.openById(PLANILHA_CONTAS_ID);
 
/** @const {Array<string>} Siglas que contam como presença ou ocupação de vaga. */
// Siglas: P = Presença, SA = Saída Autorizada, HOSP = Hospital, CERS = CERSAMI, UATI = Pernoitou na UATI, RMD = Retorno no mesmo dia após saida dasautorizada, SD = Saída Desautorizada, R = Reserva, ACA = Acautelamento, CIA = Pernoitou no CIA, CEIP = Internação provisória, Semi = Semi-Liberdade, Inter = Internação socioeducativa
const OCUPACAO = ["P", "SA", "HOSP", "CERS", "UATI", "RMD", "SD", "R", "ACA", "CIA", "CEIP", "SEMI", "INTER"];

/**
 * Gera um mapa do calendário anual que reflete a estrutura da planilha.
 * @returns {Object} Objeto com os dias de início e fim de cada mês.
 */
function gerarDiasCorridos() {
  const diasPorMes = {
    "janeiro": 31, "fevereiro": 29, "março": 31, "abril": 30, "maio": 31,
    "junho": 30, "julho": 31, "agosto": 31, "setembro": 30, "outubro": 31,
    "novembro": 30, "dezembro": 31
  };
  const diasCorridos = {};
  let diaAtual = 1;
  for (const mes in diasPorMes) {
    diasCorridos[mes] = { inicio: diaAtual, fim: diaAtual + diasPorMes[mes] - 1 };
    diaAtual += diasPorMes[mes];
  }
  return diasCorridos;
}

/**
 * Calcula o índice real da coluna na planilha com base no dia do ano.
 * @param {number} diaDoAno - O dia do ano (1 a 366).
 * @param {Object} diasCorridos - Mapa do calendário gerado por gerarDiasCorridos().
 * @returns {number} Índice da coluna na planilha (0-based).
 */
function calcularIndiceRealDaColuna(diaDoAno, diasCorridos) {
  let colunasDeSeparacao = 0;
  for (const mes in diasCorridos) {
    if (diasCorridos[mes].fim < diaDoAno) {
      colunasDeSeparacao++;
    }
  }
  return INDICE_COLUNA_INICIAL + (diaDoAno - 1) + colunasDeSeparacao;
}

function testarConfig() {
  const dias = gerarDiasCorridos();
  Logger.log(`Dias Corridos: ${JSON.stringify(dias)}`);
  const indice = calcularIndiceRealDaColuna(32, dias); // Dia 1º de fevereiro
  Logger.log(`Índice Coluna (Dia 32): ${indice}`);
}

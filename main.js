/**
 * Módulo principal do projeto Relatório Central de Vagas.
 * Orquestra a geração do relatório e fornece a interface web.
 */

function doGet() {
  const template = HtmlService.createTemplateFromFile("index");
  return template.evaluate().setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
}

function include(filename) {
  return HtmlService.createHtmlOutputFromFile(filename).getContent();
} // função para chamar a estilização CSS

function relata(mesInicio, qtdMesesString) {
  try {
    
    //mesInicio = "janeiro";
    //qtdMesesString = "1";
    
    Logger.log(`======= Iniciando geração de relatório =======`);
    Logger.log(`Parâmetros: Mês Início=${mesInicio}, Quantidade=${qtdMesesString} meses.`);

    // Validação dos parâmetros
    const qtdMeses = parseInt(qtdMesesString);
    if (!mesInicio || isNaN(qtdMeses) || qtdMeses < 1) {
      throw new Error("Parâmetros inválidos. Verifique o mês inicial e a quantidade de meses.");
    }

    // Preparação do ambiente
    limparPastaTemporaria();
    const { body: corpoDoc, id: novoDocumentoId } = criarNovoRelatorio();
    const diasCorridos = gerarDiasCorridos();
    const anoAtual = new Date().getFullYear();

    // Cálculo do período
    const nomesMeses = Object.keys(diasCorridos);
    const indiceMesInicio = nomesMeses.indexOf(mesInicio.toLowerCase());
    if (indiceMesInicio === -1) throw new Error("Mês inicial inválido.");
    const indiceMesFim = indiceMesInicio + qtdMeses - 1;
    if (indiceMesFim >= nomesMeses.length) throw new Error("Período excede o ano.");
    const nomeMesFim = nomesMeses[indiceMesFim];

    const diaInicioReal = diasCorridos[mesInicio].inicio;
    const diaFimReal = diasCorridos[nomeMesFim].fim;
    const totalDiasPeriodo = diaFimReal - diaInicioReal + 1;
    const colunaInicio = calcularIndiceRealDaColuna(diaInicioReal, diasCorridos);
    const colunaFim = calcularIndiceRealDaColuna(diaFimReal, diasCorridos);
    Logger.log(`Colunas: Início=${colunaInicio}, Fim=${colunaFim}, Dias=${totalDiasPeriodo}`);

    // Configuração do cabeçalho do documento
    corpoDoc.appendParagraph("Relatório de Ocupação de Vagas")
      .setHeading(DocumentApp.ParagraphHeading.TITLE);
    corpoDoc.appendParagraph(`Período: ${mesInicio} a ${nomeMesFim} de ${anoAtual}`)
      .appendHorizontalRule();

    // Processamento da planilha
    const { casas, grupos } = processarPlanilha(mesInicio, totalDiasPeriodo, colunaInicio, colunaFim);

    // Preenchimento das tabelas
    const tabelas = corpoDoc.getTables();
    if (tabelas.length < 3) throw new Error("O modelo de documento não contém tabelas suficientes.");

    const tabMunicipio = tabelas[0];
    const tabGrupos = tabelas[1];
    const tabCasas = tabelas[2];

    // Tabela de Município
    const totalUnidades = Object.keys(casas).length;
    const vagasTotais = totalUnidades * TOTAL_VAGAS_POR_CASA;
    const ocupacaoMaxima = Math.max(...Object.values(casas).map(c => c.max));
    const ocupacaoMinima = Math.min(...Object.values(casas).map(c => c.min));
    const totalOcupacao = Object.values(casas).reduce((sum, d) => sum + parseFloat(d.percentOcupacao), 0);
    const totalPresenca = Object.values(casas).reduce((sum, d) => sum + parseFloat(d.percentPresenca), 0);
    const mediaOcupacao = totalUnidades > 0 ? (totalOcupacao / totalUnidades).toFixed(2) : 0;
    const mediaPresenca = totalUnidades > 0 ? (totalPresenca / totalUnidades).toFixed(2) : 0;
    const modaGeral = () => {
      const frequencia = {};
      Object.values(casas).forEach(c => {
        c.contaDias.forEach(v => {
          if (v > 0) frequencia[v] = (frequencia[v] || 0) + 1;
        });
      });
      let maxFreq = 0, moda = [];
      for (const num in frequencia) {
        if (frequencia[num] > maxFreq) {
          maxFreq = frequencia[num];
          moda = [Number(num)];
        } else if (frequencia[num] === maxFreq) {
          moda.push(Number(num));
        }
      }
      return moda.length > 0 ? moda.join(", ") : "0";
    };

    tabMunicipio.getRow(1).getCell(0).setText(String(totalUnidades));
    tabMunicipio.getRow(1).getCell(1).setText(String(vagasTotais));
    tabMunicipio.getRow(1).getCell(2).setText(String(ocupacaoMaxima));
    tabMunicipio.getRow(1).getCell(3).setText(String(ocupacaoMinima));
    tabMunicipio.getRow(1).getCell(4).setText(modaGeral());
    tabMunicipio.getRow(1).getCell(5).setText(`${mediaOcupacao}%`);
    tabMunicipio.getRow(1).getCell(6).setText(`${mediaPresenca}%`);

    // Tabela de Grupos
    let rowIndex = 1;
    for (const [nome, dados] of Object.entries(grupos)) {
      const row = tabGrupos.getRow(rowIndex++);
      row.getCell(0).setText(nome);
      row.getCell(1).setText(String(dados.numUnidades));
      row.getCell(2).setText(String(dados.vagasTotais));
      row.getCell(3).setText(String(dados.max));
      row.getCell(4).setText(String(dados.min));
      row.getCell(5).setText(dados.moda.length > 0 ? dados.moda.join(", ") : "N/A"); // Ajuste feito aqui
      row.getCell(6).setText(`${dados.percentOcupacao}%`);
      row.getCell(7).setText(`${dados.percentPresenca}%`);
    }

    // Tabela de Casas
    rowIndex = 1;
    for (const [nome, dados] of Object.entries(casas)) {
      const row = tabCasas.getRow(rowIndex++);
      row.getCell(0).setText(nome);
      row.getCell(1).setText(dados.grupo);
      row.getCell(2).setText(String(dados.max));
      row.getCell(3).setText(String(dados.min));
      row.getCell(4).setText(dados.moda.join(", "));
      row.getCell(5).setText(`${dados.percentOcupacao}%`);
      row.getCell(6).setText(`${dados.percentPresenca}%`);
    }

    // Geração do PDF
    const url = gerarPDF(novoDocumentoId);
    return url;

  } catch (e) {
    Logger.log(`ERRO: ${e.message}\nStack: ${e.stack}`);
    return `Ocorreu um erro ao gerar o relatório: ${e.message}. Verifique os logs para mais detalhes.`;
  }
}

function testarRelatorio() {
  const url = relata("janeiro", "3");
  Logger.log(`URL do relatório: ${url}`);
  return url;
}


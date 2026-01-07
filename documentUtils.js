/**
 * Funções para manipulação de documentos Google Docs e PDFs no projeto: Relatório Central de Vagas.
 */

/**
 * Apaga todos os arquivos da pasta de relatórios temporários.
 * Garante que a pasta esteja limpa antes de gerar um novo relatório.
 * @returns {void}
 */
function limparPastaTemporaria() {
  const pasta = DriveApp.getFolderById(PASTA_RELATORIOS_ID);
  const arquivos = pasta.getFiles();
  while (arquivos.hasNext()) {
    arquivos.next().setTrashed(true);
  }
  Logger.log("Pasta temporária limpa.");
}

/**
 * Cria uma cópia do documento modelo e a prepara para edição.
 * @returns {{body: GoogleAppsScript.Document.Body, id: string}} Objeto com o corpo do documento e o ID do novo arquivo.
 */
function criarNovoRelatorio() {
  const arquivoModelo = DriveApp.getFileById(MODELO_RELATORIO_ID);
  const pastaDestino = DriveApp.getFolderById(PASTA_RELATORIOS_ID);
  const novoRelatorioFile = arquivoModelo.makeCopy("Relatório Central de Vagas", pastaDestino);
  const novoRelatorioId = novoRelatorioFile.getId();
  const docAberto = DocumentApp.openById(novoRelatorioId);
  Logger.log(`Novo relatório criado com ID: ${novoRelatorioId}`);
  return {
    body: docAberto.getBody(),
    id: novoRelatorioId
  };
}

/**
 * Gera o PDF a partir do documento Google Docs.
 * @param {string} documentId - ID do documento Google Docs a ser convertido em PDF.
 * @returns {string} URL de download do PDF.
 */
function gerarPDF(documentId) {
  DocumentApp.openById(documentId).saveAndClose(); 
  const pdfBlob = DriveApp.getFileById(documentId).getAs(MimeType.PDF); 
  pdfBlob.setName("Relatório_Central_de_Vagas.pdf");
  const pdfFile = DriveApp.getFolderById(PASTA_RELATORIOS_ID).createFile(pdfBlob);
  pdfFile.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW);
  Logger.log("PDF gerado com sucesso!");
  return pdfFile.getDownloadUrl();
}
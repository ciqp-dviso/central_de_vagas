// Constantes globais para pegar os dados da planilha 
const aba = planilha.getSheetByName('Página1');
const dados = aba.getDataRange().getDisplayValues();

//Função para coletar os dados da planilha 
function infoUnidades() {

  //Objeto das informações que podem ser alteradas 
  const infoUnidade = {}

  //Coleta os dados 
  dados.forEach(linha =>{

    const unidade = linha[0];
    
    //Guarda as informações dentro do objeto
    infoUnidade[unidade] = {
      endereco : linha[7],
      nomeReferencia: linha[9],
      contatonum : linha[10],
      tecnico : linha[15],
      detalheContato : linha[11]
    }
  })
 // Logger.log(infoUnidade["CASA LUCAS (ASSOC. LUCAS KARAM)"]["nomeRef"]);
}

//Função que atualiza os dados 
function atualizarInfoUnidade (nomeUnidade, novosDados) {
  try {
    
      Logger.log(novosDados);

    dados.forEach((linha, index) => {
    const unidade = linha[0];

    if (unidade === nomeUnidade) {
      const linhaPlanilha = index + 1;

      //Edita "um a um"
      if (novosDados.endereco) {aba.getRange(linhaPlanilha, 13).setValue(novosDados.endereco)};
      if (novosDados.nomeReferencia) {aba.getRange(linhaPlanilha, 10).setValue(novosDados.nomeReferencia)};
      if (novosDados.contatonum) {aba.getRange(linhaPlanilha, 11).setValue(novosDados.contatonum)};
      if (novosDados.tecnico) {aba.getRange(linhaPlanilha, 16).setValue(novosDados.tecnico)};        

      }
    });
    
    return [nomeUnidade, novosDados];
    
  } catch (e) {
    Logger.log("Erro: " + e);
    return -1;
  }
}
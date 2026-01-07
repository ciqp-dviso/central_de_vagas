/**
 * Função para o preenchimento de dados 
 * Última atualização: 09/09/2025
 * 
 * Descrição: 
 * O script coleta dados de presença por unidade através da planilha principal (PLANILHA_CONTAS_ID)
 * Ele identifica as crianças e adolescentes ativos, verifica a presença do dia atual, detecta quem pernoitou fora da unidade com base em siglas de presença especificas e organiza os dados em um objeto JSON para ser   
 * consumido pelo front-end. 
 * 
 * Retorno: 
 * Ele retorna um objeto JSON organizado por unidade, com: 
 * A data da última chamada, vagas ocupadas e livres, lista de presença por sigla e a flag de alerta. 
 *   
 * Construção do objeto final: 
 * Chamada - Dados de presença.
 * Outras  - Dados da unidade original.
 * temAlerta - flag de alerta das crianças e adolescentes que pernoitaram fora da unidade. 
 * 
*/

function myFunction() {
  //Garante que todas as alterações da planilha sejam aplicadas
  SpreadsheetApp.flush(); 
  //Pausa o script por 5 segundos para garantir o sucesso do Flush
  Utilities.sleep(5000); 
  
  const mesAno = ["JANEIRO", "FEVEREIRO", "MARÇO", "ABRIL", "MAIO", "JUNHO", "JULHO", "AGOSTO", "SETEMBRO", "OUTUBRO", "NOVEMBRO", "DEZEMBRO"];

  const dataAtual = new Date();

  const contagemPresenca = {
    'P': [], 'SA': [], 'SD': [],'R': [],'FSU': [],'RTF': [],'CR': [],'REC': [],'TR': [],'ACA': [],'AUM': [],'CEIP': [],'SEMI': [],'INTER': [],'UATI': [],'CERS': [],'CIA': [],'RMD': [],'OMA': [],'': [], 'OBT' : [], 'SAIA' : [], 'RPR' : [], 'SFA' : [], 'SAIFA' : [], 'SARJ' : [], 'SAIPCD' : [], 'NC' : [], 'HOSP': [],'DATA': "",'VAGASL': 12, 'VAGASO': 0,
  };

  const unidades = {};

  planilha.getSheetByName('Página1').getDataRange().getDisplayValues().forEach(linha => {
    if(linha[0] == ""){return;};
    unidades[linha[0]] = linha;
    unidades[linha[0]]["chamada"] = JSON.parse(JSON.stringify(contagemPresenca));
  });

  Object.keys(unidades).forEach((unidade,index) =>{

    var dia = dataAtual.getDate();
    var mes = dataAtual.getMonth();
    
    if(unidade == ""){
      return;
    }
    
    var pegaDadosUnidade = planilha.getSheetByName(unidade).getDataRange().getDisplayValues();

    var mapa = pegaDadosUnidade.slice(0,1);

    pegaDadosUnidade = pegaDadosUnidade.slice(0);  

    const posMes = mapa[0].indexOf(mesAno[mes]) + dia;
        
    var posMesUsada = posMes;

    var pessoasAtivas = pegaDadosUnidade.slice(1).filter(pessoa => {
      if ((pessoa[2] == "ATIVO" || pessoa[2] == "ATIVA") || (pessoa[18] == "ATIVO" || pessoa[18] == "ATIVA")) {
        return pessoa;
      }
    }); 

    var contdias = 0;

    var ultimasColunas = pessoasAtivas.map(presencas => presencas[posMesUsada]).join("").trim();

    while (ultimasColunas.length == 0 && posMesUsada > 21) {
      contdias += 1;
      dia -=1;
      posMesUsada -= 1;
      ultimasColunas = pessoasAtivas.map(pessoa => pessoa[posMesUsada]).join("").trim();
    }  

    if(parseInt(mapa[0][posMesUsada])>dia){
      mes -= 1;
    }

    unidades[unidade]["chamada"].fundo = '';

    if (ultimasColunas.length > 0) {
     unidades[unidade]["chamada"].DATA = ` ${mapa[0][posMesUsada]}/${mapa[0][mapa[0].indexOf(mesAno[mes])]}`;
      
     //if (contdias > 2) {
    // unidades[unidade]["chamada"].fundo = 'bg-danger-secondary'};
    
    } else {
     unidades[unidade]["chamada"].DATA = "SEM CHAMADA NO ANO";  
    }

    const siglasAlerta = ["SA", "HOSP", "CERS", "UATI", "SD", "ACA", "CIA", "CEIP", "SEMI", "INTER"];
    let alertaDetectado = false;

    pessoasAtivas.forEach(pessoa => {
     const presenca = (pessoa[posMesUsada] || "").toUpperCase().trim();
     const nomePessoa = pessoa[3];

     if (!unidades[unidade]["chamada"][presenca]){
        unidades[unidade]["chamada"][presenca] = []
     }

     unidades[unidade]["chamada"][presenca].push(nomePessoa);
  
     if (siglasAlerta.includes(presenca)) {
        alertaDetectado = true;
      }
    }); 

  
    const quantidadeAtivos = pessoasAtivas.length;
    unidades[unidade]["chamada"]["VAGASO"] = quantidadeAtivos;
    unidades[unidade]["chamada"]["VAGASL"] -= quantidadeAtivos;

  
    unidades[unidade]["temAlerta"] = alertaDetectado;

  });

  const unidadesOrg = {};

  for (let chave in unidades) {
    unidadesOrg[chave] = {
      chamada: unidades[chave].chamada,
      outras: unidades[chave],
      temAlerta: unidades[chave].temAlerta
    };
  }

  Object.keys(unidadesOrg).forEach(chave =>{
    Logger.log(unidadesOrg[chave])
  })
  return JSON.stringify(unidadesOrg);
} 


function getTecnicos() {
  const sheet = planilha.getSheetByName('Página1'); 
  const dados = sheet.getDataRange().getValues();
  
  const nomesTecnicos = dados
  .map(linha => linha[15])
  .filter(nome => nome && nome.toString().trim() !== ""); 

  
  return nomesTecnicos;
}

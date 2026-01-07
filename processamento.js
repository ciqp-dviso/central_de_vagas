/**
 * Funções para processamento de dados da planilha no projeto Relatório Central de Vagas.
 */

/**
 * Processa os dados da planilha e calcula métricas de ocupação e presença.
 * @param {string} mesInicio - Mês inicial do relatório.
 * @param {number} totalDiasPeriodo - Total de dias no período.
 * @param {number} colunaInicio - Índice da coluna inicial.
 * @param {number} colunaFim - Índice da coluna final.
 * @returns {{casas: Object, grupos: Object}} Objeto com dados das casas e grupos.
 */
function processarPlanilha(mesInicio, totalDiasPeriodo, colunaInicio, colunaFim) {
 
  
  // Validação do mês inicial
  const diasCorridos = gerarDiasCorridos();
  if (!Object.keys(diasCorridos).includes(mesInicio.toLowerCase())) {
    throw new Error(`Mês inicial inválido: ${mesInicio}. Use um mês válido como 'janeiro'.`);
  }

  // Inicialização das casas
  const casas = {};
  const dadosControle = planilha.getSheetByName("Página1").getDataRange().getDisplayValues();
  dadosControle.forEach(casa => {
    
    const nomeUnidade = casa[0]

    if (nomeUnidade === "FAVO DE MEL"){return}

    if (casa[0] && casa[0].length > 0) {
      casas[casa[0]] = {
        grupo: casa[5] || "Sem Grupo",
        sexo: casa[6] || "N/A",
        entradas: 0,
        saidas: 0,
        percentOcupacao: 0,
        percentPresenca: 0,
        contaDias: new Array(totalDiasPeriodo).fill(0), // Inicializado com 0
        min: 0,
        max: 0,
        moda: []
      };
      // Adiciona ícone ao nome da casa baseado no sexo
let iconeSexo = "";
if (casa[6] === "Masculino") {
  iconeSexo = ' <i class="bi bi-gender-male"></i>';
} else if (casa[6] === "Feminino") {
  iconeSexo = ' <i class="bi bi-gender-female"></i>';
} else if (casa[6] === "Misto") {
  iconeSexo = ' <i class="bi bi-gender-male"></i><i class="bi bi-gender-female"></i>';
}

// Cria um campo formatado para mostrar no front-end
casas[casa[0]].uaiFormatado = casa[0] + iconeSexo;

    }
  });

  // Processamento das abas
  const todasAsAbas = planilha.getSheets();
  for (const aba of todasAsAbas) {
    const nomeDaAba = aba.getName();
    if (nomeDaAba === "Página1" || nomeDaAba === "Instruções" || !casas[nomeDaAba]) continue;

    Logger.log(`Processando aba: ${nomeDaAba}`);
    const dadosDaAba = aba.getDataRange().getDisplayValues();

    let entradas = 0, saidas = 0, taxaOcupacao = 0, taxaPresenca = 0;
    let temDados = false;

    for (let i = 1; i < dadosDaAba.length; i++) {
      const linha = dadosDaAba[i];
      if (!linha[0] || linha[0] === "-") continue;

      const pessoaAjuste = linha.slice(colunaInicio, colunaFim + 1);
      if (!pessoaAjuste || pessoaAjuste.length !== (colunaFim - colunaInicio + 1)) {
        Logger.log(`Erro na aba ${nomeDaAba}, linha ${i}: pessoaAjuste inválido`);
        continue;
      }

      pessoaAjuste.forEach((celula, index) => {
        const valor = celula ? String(celula).toUpperCase().trim() : "";
        if (OCUPACAO.includes(valor)) {
          if (index < totalDiasPeriodo) {
            // Limita a contagem diária a TOTAL_VAGAS_POR_CASA
            if (casas[nomeDaAba].contaDias[index] < TOTAL_VAGAS_POR_CASA) {
              casas[nomeDaAba].contaDias[index]++;
              taxaOcupacao++;
              temDados = true;
              if (OCUPACAO.indexOf(valor) < 2) taxaPresenca++; // "P" ou "RMD"
            }
          }
        } else if (valor === "" || valor === "-") {
          // Ignorar dias sem chamadas
        } else {
          Logger.log(`Valor inválido na aba ${nomeDaAba}, linha ${i}, coluna ${index + colunaInicio}: ${valor}`);
        }
        if (valor !== "") {
          const diaAnterior = index > 0 ? String(pessoaAjuste[index - 1]).trim() : "";
          const diaSeguinte = index < pessoaAjuste.length - 1 ? String(pessoaAjuste[index + 1]).trim() : "";
          if (index > 0 && diaAnterior === "") entradas++;
          if (index < pessoaAjuste.length - 1 && diaSeguinte === "") saidas++;
        }
      });
    }

    const totalVagasPorDia = TOTAL_VAGAS_POR_CASA * totalDiasPeriodo;
    if (totalVagasPorDia > 0 && temDados) {
      casas[nomeDaAba].entradas = entradas;
      casas[nomeDaAba].saidas = saidas;
      casas[nomeDaAba].percentOcupacao = Math.min(((taxaOcupacao / totalVagasPorDia) * 100), 100).toFixed(2);
      casas[nomeDaAba].percentPresenca = Math.min(((taxaPresenca / totalVagasPorDia) * 100), 100).toFixed(2);
    } else {
      casas[nomeDaAba].percentOcupacao = "0.00";
      casas[nomeDaAba].percentPresenca = "0.00";
    }

    // Calcular máximas, mínimas e moda apenas com dados válidos
    if (temDados) {
      const valoresValidos = casas[nomeDaAba].contaDias.filter(v => v > 0 && !isNaN(v));
      if (valoresValidos.length > 0) {
        casas[nomeDaAba].max = Math.max(...valoresValidos);
        casas[nomeDaAba].min = Math.min(...valoresValidos);
        const frequencia = {};
        valoresValidos.forEach(v => {
          frequencia[v] = (frequencia[v] || 0) + 1;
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
        casas[nomeDaAba].moda = moda.length > 0 ? moda : [0];
      } else {
        casas[nomeDaAba].max = 0;
        casas[nomeDaAba].min = 0;
        casas[nomeDaAba].moda = [0];
      }
    } else {
      casas[nomeDaAba].max = 0;
      casas[nomeDaAba].min = 0;
      casas[nomeDaAba].moda = [0];
    }

    Logger.log(`Aba ${nomeDaAba}: contaDias = ${casas[nomeDaAba].contaDias}, max = ${casas[nomeDaAba].max}, min = ${casas[nomeDaAba].min}, moda = ${casas[nomeDaAba].moda}, %Ocupação = ${casas[nomeDaAba].percentOcupacao}, %Presença = ${casas[nomeDaAba].percentPresenca}`);
  }

  // Cálculo da ocupação mínima para grupos
  const grupos = {};
  for (const [nomeCasa, dadosCasa] of Object.entries(casas)) {
    const grupo = dadosCasa.grupo;
    if (!grupos[grupo]) {
      grupos[grupo] = {
        contaDias: new Array(totalDiasPeriodo).fill(0),
        numUnidades: 0,
        vagasTotais: 0
      };
    }
    grupos[grupo].numUnidades++;
    grupos[grupo].vagasTotais += TOTAL_VAGAS_POR_CASA;
    for (let i = 0; i < totalDiasPeriodo; i++) {
      grupos[grupo].contaDias[i] += dadosCasa.contaDias[i];
    }
    Logger.log(`Processando casa ${nomeCasa} no grupo ${grupo}`);
  }

  for (const grupo in grupos) {
    const somaDiaria = grupos[grupo].contaDias;
    grupos[grupo].min = somaDiaria.some(v => v > 0) ? Math.min(...somaDiaria.filter(v => v > 0)) : 0;
    grupos[grupo].max = Math.max(...somaDiaria);
    const casasPercentOcupacao = Object.values(casas)
      .filter(c => c.grupo === grupo)
      .reduce((sum, c) => sum + parseFloat(c.percentOcupacao || 0), 0);
    grupos[grupo].percentOcupacao = grupos[grupo].numUnidades > 0 ? (casasPercentOcupacao / grupos[grupo].numUnidades).toFixed(2) : "0.00";
    const casasPercentPresenca = Object.values(casas)
      .filter(c => c.grupo === grupo)
      .reduce((sum, c) => sum + parseFloat(c.percentPresenca || 0), 0);
    grupos[grupo].percentPresenca = grupos[grupo].numUnidades > 0 ? (casasPercentPresenca / grupos[grupo].numUnidades).toFixed(2) : "0.00";

    // Calcular moda por grupo
    const frequencia = {};
    somaDiaria.forEach(v => {
      if (v > 0) frequencia[v] = (frequencia[v] || 0) + 1;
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
    grupos[grupo].moda = moda.length > 0 ? moda : [0];
    Logger.log(`Grupo ${grupo}, Moda: ${grupos[grupo].moda}`);
  }

  return { casas, grupos };
}

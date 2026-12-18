// Apps Script do formulário de votação popular ARJORE 2026.
// Cole este código no editor de script da planilha de respostas:
// Extensões > Apps Script. Depois, em Implantar > Nova implantação > App da Web,
// com "Executar como: Eu" e "Quem tem acesso: Qualquer pessoa", copie a URL /exec
// e cole na constante ENVIO_URL do index.html.

const PLANILHA_ID = "1_tpSKXKJxgUBBldzlNW3ZPPP5ojCbeUhb-LZ_U_EvM8";

const CABECALHO = [
  "Data e hora",
  "Título Destaque Nacional de Jornalismo",
  "Título Destaque Estadual de Jornalismo",
  "Título Melhor Cobertura Jornalística",
  "Título Melhor Matéria Jornalística Institucional"
];

// Impede que um texto enviado seja lido como fórmula na planilha
function seguro(valor) {
  const texto = String(valor == null ? "" : valor);
  return /^[=+\-@]/.test(texto) ? "'" + texto : texto;
}

function doPost(e) {
  try {
    const dados = JSON.parse(e.postData.contents);
    const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheets()[0];

    if (aba.getLastRow() === 0) {
      aba.appendRow(CABECALHO);
    }

    aba.appendRow([
      seguro(dados.data),
      seguro(dados.nacional),
      seguro(dados.estadual),
      seguro(dados.cobertura),
      seguro(dados.institucional)
    ]);

    return ContentService
      .createTextOutput(JSON.stringify({ ok: true }))
      .setMimeType(ContentService.MimeType.JSON);
  } catch (erro) {
    console.error("Falha ao gravar voto: " + erro);
    return ContentService
      .createTextOutput(JSON.stringify({ ok: false }))
      .setMimeType(ContentService.MimeType.JSON);
  }
}

// ---------------------------------------------------------------
// Resultados (usados pelo painel resultados.html)
// Defina a CHAVE abaixo DIRETO no editor do Apps Script (não no GitHub,
// que é público). Ela deve ser a mesma senha digitada na tela do evento.
// Depois: Implantar > Gerenciar implantações > editar > Nova versão > Implantar.
// ---------------------------------------------------------------
const CHAVE_RESULTADOS = "TROQUE_ESTA_CHAVE";
const COLUNAS = ["nacional", "estadual", "cobertura", "institucional"];

function doGet(e) {
  const chave = e && e.parameter && e.parameter.chave;
  if (CHAVE_RESULTADOS === "TROQUE_ESTA_CHAVE" || chave !== CHAVE_RESULTADOS) {
    return saidaJson({ ok: false, erro: "acesso negado" });
  }
  const aba = SpreadsheetApp.openById(PLANILHA_ID).getSheets()[0];
  const linhas = aba.getLastRow() > 1
    ? aba.getRange(2, 1, aba.getLastRow() - 1, 5).getValues()
    : [];
  const resultado = {};
  COLUNAS.forEach(function (nome, i) {
    const contagem = {};
    linhas.forEach(function (linha) {
      let voto = String(linha[i + 1] || "").replace(/^'/, "").trim();
      if (voto) contagem[voto] = (contagem[voto] || 0) + 1;
    });
    resultado[nome] = contagem;
  });
  return saidaJson({ ok: true, total: linhas.length, resultado: resultado });
}

function saidaJson(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

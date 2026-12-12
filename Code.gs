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

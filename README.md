function onFormSubmit(e) {
  var sheet = e.range.getSheet(); // Melhor usar e.range.getSheet() para garantir que é a aba correta
  var row = e.range.getRow();

  // Pega o e-mail da pessoa (ajuste a coluna conforme necessário)
  var email = sheet.getRange(row, 2).getValue(); // Coluna 2 = e-mail

  // Abre o formulário pelo ID (mais seguro que usar URL)
  var form = FormApp.openById("ID_DO_SEU_FORM"); // Substitua pelo ID real do formulário

  // Obtém todas as respostas
  var responses = form.getResponses();

  // Verifica se há respostas antes de acessar a última
  if (responses.length === 0) {
    Logger.log("Nenhuma resposta encontrada.");
    return;
  }

  var lastResponse = responses[responses.length - 1];
  var editUrl = lastResponse.getEditResponseUrl();

  // Envia o e-mail com o link de edição
  MailApp.sendEmail({
    to: email,
    subject: "Link para editar sua resposta",
    body: "Olá! Aqui está o link para editar sua resposta ao formulário:\n\n" + editUrl
  });
}


// --- CONFIGURAÇÕES GLOBAIS ---
// !!! IMPORTANTE: PREENCHA O ID DA SUA PASTA DO GOOGLE DRIVE AQUI !!!
const ID_PASTA_DRIVE = "https://drive.google.com/drive/folders/1jWRQQrXscJDnOHaj-FK28H2qON-XXGki?usp=drive_link";

// --- MENU E INTERFACE ---
function onOpen() {
    SpreadsheetApp.getUi()
        .createMenu('Relatórios')
        .addItem('Gerar Análise da Turma (Exibir)', 'exibirRelatorioAnalise')
        .addSeparator()
        .addItem('Enviar Resumo por E-mail Agora', 'enviarResumoDiarioPorEmail')
        .addToUi();
}

function exibirRelatorioAnalise() {
    const relatorio = gerarRelatorioAnaliseTurma();
    const htmlOutput = HtmlService.createHtmlOutput('<pre>' + relatorio + '</pre>')
        .setWidth(600)
        .setHeight(450);
    SpreadsheetApp.getUi().showModalDialog(htmlOutput, 'Análise da Turma - Gerada pelo Gemini');
}

// --- WEB APP (RECEBIMENTO DE DADOS) ---
function doPost(e) {
    try {
        const data = JSON.parse(e.postData.contents);
        if (data && data.action === 'salvarImagem') {
            const resultado = _salvarImagem(data);
            return ContentService.createTextOutput(JSON.stringify(resultado)).setMimeType(ContentService.MimeType.JSON);
        }
        // Fallback para o método antigo, se necessário
        const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Lançamentos");
        s.appendRow([new Date(), data.matricula, data.identificacaoGemini, data.status, data.correcaoAluno || ""]);
        return ContentService.createTextOutput(JSON.stringify({ "status": "success" })).setMimeType(ContentService.MimeType.JSON);
    } catch (error) {
        return ContentService.createTextOutput(JSON.stringify({ "status": "error", "message": error.toString() })).setMimeType(ContentService.MimeType.JSON);
    }
}

function _salvarImagem(dados) {
    try {
        const { imagemBase64, matricula } = dados;
        const dadosPuros = imagemBase64.split(',');
        const contentType = dadosPuros[0].match(/:(.*?);/)[1];
        const bytes = Utilities.base64Decode(dadosPuros[1]);
        const blob = Utilities.newBlob(bytes, contentType, `aluno_${matricula}_${new Date().getTime()}.jpg`);
        const pasta = DriveApp.getFolderById(ID_PASTA_DRIVE);
        const arquivo = pasta.createFile(blob);
        const urlArquivo = arquivo.getUrl();
        const planilhaLancamentos = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Lançamentos");
        planilhaLancamentos.appendRow([new Date(), matricula, urlArquivo, "Aguardando Análise", ""]);
        return { "status": "success", "message": "Imagem salva e registrada!", "fileUrl": urlArquivo };
    } catch (error) {
        return { "status": "error", "message": `Erro no servidor: ${error.toString()}` };
    }
}

// --- AUTOMAÇÃO E RELATÓRIOS ---
function enviarResumoDiarioPorEmail() {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const configSheet = ss.getSheetByName("Configurações");
    const emailProfessor = configSheet.getRange("B1").getValue();
    if (!emailProfessor) return;
    const nomePlanilha = ss.getName();
    const dataHoje = new Date();
    const relatorioAnalise = gerarRelatorioAnaliseTurma();
    const relatorioEstoqueHtml = gerarRelatorioEstoque();
    const assunto = `Resumo Diário Completo - ${nomePlanilha} - ${dataHoje.toLocaleDateString("pt-BR")}`;
    const corpoHtml = `<html><body><h2>Resumo da atividade dos alunos.</h2><hr><h3>Análise da Turma</h3><div style="background-color: #f5f5f5; border-left: 5px solid #1976d2; padding: 15px; white-space: pre-wrap;">${relatorioAnalise.replace(/\n/g, '<br>')}</div><hr style="margin-top: 25px;"><div style="background-color: #fffde7; padding: 15px; margin-top: 20px;">${relatorioEstoqueHtml}</div></body></html>`;
    MailApp.sendEmail({ to: emailProfessor, subject: assunto, htmlBody: corpoHtml });
    salvarRelatorioNoHistorico(relatorioAnalise, relatorioEstoqueHtml);
}

function salvarRelatorioNoHistorico(relatorioAnalise, relatorioEstoqueHtml) {
    const historicoSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Histórico de Relatórios");
    const relatorioCompleto = `ANÁLISE:\n${relatorioAnalise}\n\nESTOQUE:\n${relatorioEstoqueHtml.replace(/<[^>]*>/g, "\n").trim()}`;
    historicoSheet.appendRow([new Date(), relatorioCompleto]);
}

// --- ANÁLISE COM GEMINI ---
function gerarRelatorioAnaliseTurma() {
    // !!! IMPORTANTE: PREENCHA A SUA CHAVE DE API AQUI !!!
    const suaChaveApi = "AIzaSyCzlC4XSYydvavKzjdBMIkNBg3KAPwUSyE";
    const urlApi = `https://generativelen/v1beta/models/gemini-pro-vision:generateContent?key=${suaChaveApi}`;
    const s = SpreadsheetApp.getActiveSpreadsheet().getSheetByName("Lançamentos");
    if (s.getLastRow() <= 1) return "Nenhuma atividade registrada.";
    const dados = s.getRange(2, 2, s.getLastRow() - 1, 2).getValues();
    const promptInicial = `Analise os dados de uma aula prática e gere um relatório de "Análise da Turma". Para cada aluno, você receberá a matrícula e uma foto. A moeda de 1 real na foto serve como referência de escala. O relatório deve conter: 1. Resumo executivo. 2. Pontos Fortes. 3. Pontos de Melhoria. 4. Sugestão para a próxima aula. Comece a análise:\n\n`;
    const parts = [{ "text": promptInicial }];
    try {
        dados.forEach(linha => {
            const [matricula, urlImagem] = linha;
            if (urlImagem && urlImagem.startsWith('http')) {
                parts.push({ "text": `--- Aluno Matrícula: ${matricula} ---` });
                const blobImagem = UrlFetchApp.fetch(urlImagem).getBlob();
                parts.push({ "inlineData": { "mimeType": blobImagem.getContentType(), "data": Utilities.base64Encode(blobImagem.getBytes()) } });
            }
        });
        const payload = { "contents": [{ "parts": parts }] };
        const options = { 'method': 'post', 'contentType': 'application/json', 'payload': JSON.stringify(payload), 'muteHttpExceptions': true };
        const response = UrlFetchApp.fetch(urlApi, options);
        const data = JSON.parse(response.getContentText());
        if (data.candidates && data.candidates[0].content) return data.candidates[0].content.parts[0].text;
        return `Erro ao gerar relatório: ${JSON.stringify(data)}`;
    } catch (error) {
        return `Erro crítico: ${error.toString()}`;
    }
}

function gerarRelatorioEstoque() {
// (Esta função não foi modificada)
// ... cole a função gerarRelatorioEstoque() das conversas anteriores aqui ...

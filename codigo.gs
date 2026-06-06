// =====================================================
// CONFIGURAÇÕES
// =====================================================
const PASTA_ID = "(ID_DA_PASTA_OU_SHARED_DRIVE)";
const ORIGEM = "(Colocar o nome da pasta)";
const LIMITE_TEMPO = 240000; // 4 minutos
const LIMITE_ITENS = 500;
// =====================================================
// FUNÇÃO PRINCIPAL
// =====================================================
function auditoriaSharedDriveEscalavel() {
const inicioExecucao = Date.now();
const props =
PropertiesService.getScriptProperties();
const ss =
SpreadsheetApp.getActiveSpreadsheet();
let sheet =
ss.getSheetByName("Auditoria API");
if (!sheet) {
sheet =
ss.insertSheet("Auditoria API");
}
// =====================================================
// INICIALIZA
// =====================================================
let iniciado =
props.getProperty("INICIADO");
if (!iniciado) {
sheet.clear();
sheet.appendRow([
"Origem",
"Caminho",
"Tipo Item",
"Nome",
"ID",
"Tipo Arquivo",
"Proprietário",
"Email Compartilhado",
"Tipo Permissão",
"Nível Acesso",
"Público?",
"Link",
"Última Modificação"
]);
// FILA INICIAL
const filaInicial = [{
pastaId: PASTA_ID,
caminho: ORIGEM
}];
props.setProperty(
"filaPastas",
JSON.stringify(filaInicial)
);
props.setProperty(
"INICIADO",
"SIM"
);
}
// =====================================================
// RECUPERA FILA
// =====================================================
let fila =
JSON.parse(
props.getProperty("filaPastas")
) || [];
// =====================================================
// ARRAY DE RESULTADOS
// =====================================================
const linhas = [];
// =====================================================
// CONTADOR
// =====================================================
let contador = 0;
// =====================================================
// PROCESSAMENTO DA FILA
// =====================================================
while (fila.length > 0) {
// =====================================================
// CONTROLE DE TEMPO
// =====================================================
const tempoAtual =
Date.now() - inicioExecucao;
if (
tempoAtual > LIMITE_TEMPO ||
contador >= LIMITE_ITENS
) {
Logger.log(
"Limite atingido. Salvando progresso..."
);
salvarEstado(
fila,
linhas,
sheet
);
criarTrigger();
return;
}
// =====================================================
// REMOVE PRIMEIRA PASTA DA FILA
// =====================================================
const atual =
fila.shift();
const pastaId =
atual.pastaId;
const caminhoAtual =
atual.caminho;
// =====================================================
// PAGINAÇÃO
// =====================================================
let pageToken = null;
do {
const response =
Drive.Files.list({
q:
`'${pastaId}' in parents and trashed = false`,
includeItemsFromAllDrives: true,
supportsAllDrives: true,
corpora: "allDrives",
pageSize: 100,
pageToken: pageToken,
fields:
"nextPageToken,
files(id,name,mimeType,owners,webViewLink,modifiedTime)"
});
const files =
response.files || [];
// =====================================================
// PROCESSA ITENS
// =====================================================
files.forEach(file => {
try {
// =====================================================
// IGNORA ATALHOS
// =====================================================
if (
file.mimeType ===
"application/vnd.google-apps.shortcut"
) {
return;
}
// =====================================================
// IDENTIFICA PASTA
// =====================================================
const ehPasta =
file.mimeType ===
"application/vnd.google-apps.folder";
// =====================================================
// CAMINHO
// =====================================================
const caminhoCompleto =
caminhoAtual +
"/" +
file.name;
// =====================================================
// PERMISSÕES
// =====================================================
const permissoesResponse =
Drive.Permissions.list(
file.id,
{
supportsAllDrives: true,
fields:
"permissions(id,emailAddress,displayName,domain,type,role)"
}
);
const permissoes =
permissoesResponse.permissions || [];
// =====================================================
// DADOS
// =====================================================
const nome =
file.name || "";
const fileId =
file.id || "";
const mimeType =
file.mimeType || "";
const owner =
file.owners &&
file.owners.length > 0
? file.owners[0].emailAddress
: "Shared Drive";
const link =
file.webViewLink || "";
const ultimaModificacao =
file.modifiedTime || "";
// =====================================================
// PÚBLICO
// =====================================================
let publico = "NÃO";
if (
permissoes.some(
p => p.type === "anyone"
)
) {
publico = "SIM";
}
// =====================================================
// PROCESSA PERMISSÕES
// =====================================================
if (permissoes.length > 0) {
permissoes.forEach(permission => {
const email =
permission.emailAddress ||
permission.domain ||
permission.displayName ||
permission.id ||
"Sem identificação";
const tipo =
permission.type || "";
const role =
permission.role || "";
linhas.push([
ORIGEM,
caminhoCompleto,
ehPasta
? "Pasta"
: "Arquivo",
nome,
fileId,
mimeType,
owner,
email,
tipo,
role,
publico,
link,
ultimaModificacao
]);
});
} else {
linhas.push([
ORIGEM,
caminhoCompleto,
ehPasta
? "Pasta"
: "Arquivo",
nome,
fileId,
mimeType,
owner,
"Sem permissões",
"",
"",
publico,
link,
ultimaModificacao
]);
}
// =====================================================
// ADICIONA SUBPASTAS NA FILA
// =====================================================
if (ehPasta) {
fila.push({
pastaId: file.id,
caminho: caminhoCompleto
});
}
contador++;
} catch (e) {
Logger.log(
"Erro no item: " +
file.id
);
Logger.log(e);
}
});
pageToken =
response.nextPageToken;
} while (pageToken);
}
// =====================================================
// FINALIZA
// =====================================================
salvarEstado(
[],
linhas,
sheet
);
props.deleteProperty(
"filaPastas"
);
props.deleteProperty(
"INICIADO"
);
removerTriggers();
Logger.log(
"Auditoria concluída!"
);
}
// =====================================================
// SALVA ESTADO
// =====================================================
function salvarEstado(
fila,
linhas,
sheet
) {
const props =
PropertiesService.getScriptProperties();
props.setProperty(
"filaPastas",
JSON.stringify(fila)
);
if (linhas.length > 0) {
const ultimaLinha =
sheet.getLastRow() + 1;
sheet
.getRange(
ultimaLinha,
1,
linhas.length,
linhas[0].length
)
.setValues(linhas);
}
}
// =====================================================
// CRIA TRIGGER
// =====================================================
function criarTrigger() {
removerTriggers();
ScriptApp.newTrigger(
"auditoriaSharedDriveEscalavel"
)
.timeBased()
.after(10000)
.create();
}
// =====================================================
// REMOVE TRIGGERS
// =====================================================
function removerTriggers() {
const triggers =
ScriptApp.getProjectTriggers();
triggers.forEach(trigger => {
if (
trigger.getHandlerFunction() ===
"auditoriaSharedDriveEscalavel"
) {
ScriptApp.deleteTrigger(
trigger
);
}
}
)
;
}

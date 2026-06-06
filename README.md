# auditoria-shared-drive-apps-script
Script em Google Apps Script para auditoria de permissões em arquivos e pastas de um Google Shared Drive.
# Auditoria de Permissões em Shared Drive com Google Apps Script

Este projeto contém um script em Google Apps Script para realizar auditoria de permissões em arquivos e pastas de um Google Shared Drive.

O objetivo é percorrer uma estrutura de pastas do Google Drive compartilhado, identificar arquivos, pastas, permissões, responsáveis, links, tipos de acesso e registrar essas informações em uma planilha do Google Sheets.

## Funcionalidades

- Auditoria de arquivos e pastas em Shared Drive.
- Listagem de permissões por item.
- Identificação de arquivos públicos.
- Registro de proprietário, tipo de arquivo, nível de acesso e última modificação.
- Geração automática de relatório em uma aba chamada `Auditoria API`.
- Processamento escalável com controle de tempo.
- Uso de trigger automático para continuar a execução em grandes volumes de arquivos.

## Tecnologias utilizadas

- Google Apps Script
- Google Drive API
- Google Sheets
- JavaScript


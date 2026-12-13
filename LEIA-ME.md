# Controle de Descargas — suplemento do Excel

Painel lateral do Excel (Office.js) que usa as **tabelas desta pasta de trabalho** como banco de dados.

## Arquivos
- `manifest-app.xml` — manifesto do app (Excel → Página Inicial → Suplementos → Meus Suplementos → Carregar Meu Suplemento).
- `app/taskpane.html` — tela (painel, resumo, importar base Ravex, cadastros, histórico).
- `app/excel-backend.js` — `ExcelBackend`: mesmas funções do back-end `Local`.
- `app/logica.js` — leitura e agrupamento da base Ravex.
- `manifest.xml` + `taskpane.html` — prova de conceito (botão OK em A1).
- `testes/` — testes com um Excel simulado (`node testes/teste-backend.js Controle_Descargas.xlsx`).

## Tabelas criadas automaticamente no primeiro acesso
tViagens, tClientes, tHistViagens, tHistClientes, tVeiculos, tTransportadoras, tGerentes, tNegocios, tStatus, tSupervisorGerente, tItens, tEquipe, tConfig — uma por aba.

Fora do Excel (abrindo a página no navegador) o app roda em modo demonstração.

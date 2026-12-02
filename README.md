# Agenda do Auditório

Sistema de Gestão e Agendamento do Auditório Hospitalar.

## Versão 0.1 — Fundação

- Portal público responsivo: calendário mensal, programação diária, horários vagos, estado atual, modo demonstração explícito.
- Portal administrativo: demonstração local de agenda 24h, cadastro, edição, cancelamento, movimentação por arrastar, verificação de conflitos e impressão da lista. Nenhuma persistência de dados.
- Manifesto e service worker para instalação PWA e cache apenas da interface.
- Backend Apps Script somente leitura, com redução de informações públicas.
- Base Google Sheets privada com oito abas.

## Implantação

Siga [backend/SETUP.md](backend/SETUP.md). Configure o GitHub Pages a partir da branch main, raiz. Após implantar a API pública, configure somente sua URL /exec em js/config.js. Não coloque senhas, tokens, dados reais ou credenciais no repositório.

## Próximas etapas

1. Validar hospedagem, comunicação entre navegador e Apps Script e instalação em celular.
2. Autenticação e permissões administrativas, gravação com bloqueio de concorrência, histórico e reagendamento.
3. Solicitações, verificação institucional, alternativas e e-mails.
4. QR Code, comprovantes, impressão mensal/semanal e testes de implantação.

## Validação desta etapa

Sintaxe dos arquivos JavaScript e manifesto verificada. API exercitada com planilha simulada: eventos privados, cancelados, bloqueios e passagem entre meses. Não há teste de ponta a ponta em ambiente implantado até o momento.

Não utilizar o modo demonstração para reservas reais.

## Versão 0.2 — Administração real

Código em [backend/admin](backend/admin/). Siga [a implantação administrativa](backend/admin/SETUP.md), em projeto Apps Script separado. A consulta pública existente continua somente leitura. O botão Secretaria e a rota /admin/ do GitHub Pages apontam para a implantação administrativa autenticada. A implantação foi informada pelo responsável; a autenticação e a gravação real ainda precisam de teste de aceite em conta autorizada. Testes simulados: autorização, criação, sobreposição, adjacência, alteração de versão, cancelamento, auditoria, texto literal e datas. Nenhum dado real foi criado nesta etapa.

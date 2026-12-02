# Implantação administrativa v0.2

Este é um **segundo projeto Apps Script**, separado da consulta pública já implantada. Não substitua o Code.gs da primeira implantação. O projeto público deve permanecer somente leitura.

## Configurar (uma vez)
1. Acesse https://script.google.com/home/projects/create usando a conta proprietária da planilha. Nomeie o projeto Agenda do Auditório — Administração.
2. Substitua o conteúdo de Code.gs pelo arquivo [Code.gs](Code.gs) deste diretório.
3. Crie um arquivo HTML chamado Index (o editor acrescenta .html) e cole [Index.html](Index.html) integralmente.
4. Em Serviços (+), adicione Google Sheets API, versão v4, identificador Sheets. Se usar um projeto Cloud padrão personalizado, habilite também a API nesse projeto. Salve.
5. Em Configurações do projeto > Propriedades do script, adicione SPREADSHEET_ID (ID da planilha privada) e ADMIN_EMAILS (lista de endereços Google autorizados, separados por vírgula). Comece só com a conta proprietária. Não exponha propriedades em GitHub.
6. Ajuste o fuso para America/Campo_Grande, se disponível nas configurações. O código usa explicitamente esse fuso.
7. Implantar > Nova implantação > Aplicativo da Web. Executar como: **Usuário que está acessando o aplicativo da Web**. Quem pode acessar: usuários com conta Google (ou apenas o domínio da organização, se disponível e compatível). Não selecionar acesso anônimo. Autorize os escopos necessários.
8. Envie o endereço /exec administrativo ao desenvolvedor para ligar o botão Secretaria do GitHub Pages. Não compartilhe tokens ou senhas.

## Testes de aceite
- A conta proprietária autorizada abre a agenda; outra conta não listada recebe acesso negado. Teste em janela anônima/conta separada.
- Crie uma reserva de teste identificada e privada; veja a linha em AGENDAMENTOS e a ação em HISTORICO. Confira a consulta pública.
- Tente criar reserva sobreposta; deve ser recusada. Teste adjacência, edição e cancelamento. A reserva cancelada deve sumir da agenda pública, mantendo a linha e o histórico.
- Teste duas sessões concorrentes, agendamento atravessando meia-noite e impressão de comprovante.
- Cancele a reserva de teste no final.

## Acesso da secretaria
A conta Google deve constar em ADMIN_EMAILS e possuir acesso de edição à planilha. O sistema valida a identidade ativa e efetiva no servidor em todas as operações. Não compartilhe a planilha publicamente. Se o e-mail institucional não tiver conta Google, é necessário providenciar uma identidade Google autorizada ou definir outro mecanismo de autenticação.

Como o app executa com os direitos do usuário, editores da planilha conseguem acessá-la diretamente. Restrinja editores a pessoas de confiança, oriente o uso exclusivo do aplicativo e proteja a base conforme política institucional. O histórico não é inviolável contra um editor da planilha. O lock só coordena gravações deste projeto: **todas as futuras aprovações e alterações de AGENDAMENTOS devem passar pelo mesmo projeto administrativo**. Não criar outro escritor independente.

## Escopo
A v0.2 oferece calendário mensal, grade diária, cadastro, edição, cancelamento lógico, bloqueio, arraste com confirmação, comprovante e lista diária imprimíveis. Gravação e histórico na mesma requisição atômica Sheets API. Controle de concorrência e versão. Temas privados por padrão. Solicitações, recorrência, redimensionamento de cards, e-mails, QR Code e impressão semanal/mensal ainda pendentes. Testes simulados não substituem teste real em implantação.

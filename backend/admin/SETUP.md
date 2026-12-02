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
8. Envie o endereço /exec administrativo ao desenvolvedor para ligar o botão Recepção do GitHub Pages. Não compartilhe tokens ou senhas.

## Testes de aceite
- A conta proprietária autorizada abre a agenda; outra conta não listada recebe acesso negado. Teste em janela anônima/conta separada.
- Crie uma reserva de teste identificada e privada; veja a linha em AGENDAMENTOS e a ação em HISTORICO. Confira a consulta pública.
- Tente criar reserva sobreposta; deve ser recusada. Teste adjacência, edição e cancelamento. A reserva cancelada deve sumir da agenda pública, mantendo a linha e o histórico.
- Teste duas sessões concorrentes, agendamento atravessando meia-noite e impressão de comprovante.
- Cancele a reserva de teste no final.

## Acesso da recepção
A conta Google deve constar em ADMIN_EMAILS e possuir acesso de edição à planilha. O sistema valida a identidade ativa e efetiva no servidor em todas as operações. Não compartilhe a planilha publicamente. Se o e-mail institucional não tiver conta Google, é necessário providenciar uma identidade Google autorizada ou definir outro mecanismo de autenticação.

Como o app executa com os direitos do usuário, editores da planilha conseguem acessá-la diretamente. Restrinja editores a pessoas de confiança, oriente o uso exclusivo do aplicativo e proteja a base conforme política institucional. O histórico não é inviolável contra um editor da planilha. O lock só coordena gravações deste projeto: **todas as futuras aprovações e alterações de AGENDAMENTOS devem passar pelo mesmo projeto administrativo**. Não criar outro escritor independente.

## Escopo
A v0.2 oferece calendário mensal, grade diária, cadastro, edição, cancelamento lógico, bloqueio, arraste com confirmação, comprovante e lista diária imprimíveis. Gravação e histórico na mesma requisição atômica Sheets API. Controle de concorrência e versão. Temas privados por padrão. Solicitações, recorrência, redimensionamento de cards, e-mails, QR Code e impressão semanal/mensal ainda pendentes. Testes simulados não substituem teste real em implantação.

## Correção de acesso v0.2.1

Substitua os arquivos Code.gs e Index.html pelos deste diretório. Nas configurações do projeto, marque a opção de mostrar appsscript.json no editor e substitua o manifesto pelo arquivo [appsscript.json](appsscript.json) fornecido aqui. Ele declara os escopos de identificação Google e de planilhas, o serviço Sheets v4 e a execução como usuário que acessa. Preserve as propriedades do script. Salve, execute verificarConfiguracao na conta proprietária e conceda as permissões solicitadas; o registro esperado é R00. Edite a implantação administrativa existente, selecione Nova versão e confirme Executar como usuário que acessa e acesso a usuários com conta Google. Se necessário, teste em janela privativa com somente a conta autorizada conectada. A implantação pública não deve ser alterada.

Códigos: R01 propriedades ausentes; R02 identidade não disponível; R03 identidade de execução divergente; R04 conta não autorizada; R05 base inacessível; R06 arquivo HTML inválido ou ausente; R07 serviço Sheets ausente (no teste do editor); R99 falha inesperada. Não autorizar com base apenas em getEffectiveUser quando a identidade ativa não estiver disponível.

## Correção R06 — v0.2.2 (vigente)

A interface passou a ser incorporada ao Code.gs. Em instalações que já estão na v0.2.1, substitua **somente Code.gs** pelo arquivo atual. O Index.html separado não é mais usado pela implantação; mantenha-o como está ou remova-o posteriormente. Não altere manifesto, propriedades nem a implantação pública. Salve e execute verificarConfiguracao. A função agora também renderiza a interface com HtmlService e testa seu conteúdo; o registro esperado é R00 — Identidade, acesso à base e interface confirmados (v0.2.2). Se falhar, copie somente a mensagem de erro do registro de execução, sem dados privados. Se funcionar, edite a implantação administrativa existente e publique uma nova versão. O endereço /exec permanece o mesmo. A autenticação continua obrigatória. O Index.html do repositório é o fonte de manutenção; o bundle dentro de Code.gs deve ser regenerado após cada mudança de interface.

## Atualização v0.2.3

Substitua somente Code.gs pela versão atual e execute verificarConfiguracao antes de publicar nova versão na implantação existente. O HTML integrado acompanha as mudanças de interface; não altere o manifesto, propriedades ou projeto público. A privacidade global tema_publico permanece como configurada. Os portais são independentes: acesso administrativo pela rota /admin/ ou URL /exec, sem links na consulta pública.

## Atualização v0.2.4

Substitua somente o Code.gs administrativo, execute verificarConfiguracao e publique uma nova versão da implantação existente. A verificação de conflitos agora é exibida no formulário e repetida sob lock ao salvar. Somente usuários administrativos autenticados podem consultar nomes e horários dos conflitos. O portal público consulta a API GET já configurada; não é necessário reimplantar o backend público para esta atualização.

## Atualização v0.3.0 — gerenciamento

Substitua apenas Code.gs administrativo, salve, execute verificarConfiguracao e publique uma nova versão na implantação existente. Não altere manifesto ou projeto público. Nenhuma nova aba é exigida: categorias em TIPOS_EVENTOS, parâmetros e modelos de e-mail em CONFIGURACOES, trilha em HISTORICO. O usuário administrador é o primeiro e-mail de ADMIN_EMAILS por padrão; a propriedade opcional MANAGER_EMAILS pode indicar explicitamente os administradores dentre as contas já autorizadas. A Recepção consulta agenda e histórico de agendamentos, sem alterar configurações. A lista de acessos é somente leitura; continue gerenciando a autorização nas propriedades do script. A impressão de histórico corresponde à página filtrada exibida. Modelos têm prévia fictícia, não enviam e-mails. O fim do dia é exibido como 23:59; a meia-noite continua sendo o limite real dos cálculos. Teste as telas com sua conta antes de liberar à equipe.

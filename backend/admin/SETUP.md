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

# Atualização v0.4.0 — login próprio e solicitações

## Atenção à migração
Esta atualização altera a identidade de execução: a conta Google proprietária continua autorizando os serviços, mas os operadores usam usuário e senha do sistema. Não publique nenhuma versão antiga como "Executar como eu / Qualquer pessoa". Somente a v0.4.0 possui a nova barreira de autenticação em cada RPC administrativa. Não compartilhe a planilha ou o projeto Apps Script com os operadores comuns.

1. No projeto **administrativo existente** (não no Apps Script público), substitua Code.gs pelo arquivo deste diretório. Substitua também appsscript.json. Preserve SPREADSHEET_ID e serviço Sheets v4. ADMIN_EMAILS e MANAGER_EMAILS antigos deixam de ser utilizados na v0.4.0.
2. Crie temporariamente um arquivo Script chamado Inicializacao, cole o conteúdo de PRIMEIRO-ACESSO.gs e salve. Execute prepararPrimeiroAcesso no editor com a conta proprietária. Autorize Planilhas e envio de e-mail. Verifique R00 e copie o código privado de 96 caracteres do registro de execução para uso próprio. Validade 30 minutos. Não compartilhe o código.
3. **Apague o arquivo Inicializacao do editor e salve antes de implantar.** O helper não deve estar na versão publicada.
4. Editar a implantação administrativa existente > Nova versão. Executar como **Eu** (proprietário que implanta); Quem pode acessar **Qualquer pessoa** (inclusive sem conta Google). Não confunda com "qualquer pessoa com conta Google". Preserve a URL /exec. Se a política institucional não permitir execução anônima, não prossiga: será necessário outro backend.
5. Abra o endereço administrativo em uma janela privativa, escolha Primeiro acesso do administrador, cadastre nome, usuário e senha com pelo menos 12 caracteres e cole o código privado gerado. O código é de uso único. Se expirar antes do primeiro cadastro, repita os passos 2 e 3 e gere novo código, sem compartilhar o registro.
6. Cadastre um usuário Comum em Configurações > Usuários e permissões. Teste login em outra janela, acesso à agenda, solicitação e impossibilidade de gerenciar usuários/configurações. Desative a conta de teste e confira a revogação da sessão. Verifique também que chamadas sem sessão não têm acesso. A sessão dura até 4 horas e pode expirar antes por limitação do cache do Apps Script. O navegador usa Web Crypto (PBKDF2-SHA256, 600.000 iterações); a credencial derivada recebe HMAC com segredo no servidor. Não há senha em texto aberto ou token em GitHub/planilha; os registros de login ficam nas propriedades privadas do script. Ainda não houve auditoria de segurança externa.
7. Para liberar solicitações, configure o domínio institucional real e marque Habilitar solicitações on-line. O formulário está no mesmo endereço /exec administrativo com ?view=solicitar (rota própria, sem links para administração). Teste com um e-mail institucional sob seu controle, código de confirmação, lista de pendências, decisão, e-mail e agenda pública. O botão do portal GitHub será conectado após confirmar esta implantação, evitando encaminhar colaboradores para uma versão antiga. A consulta pública existente permanece intacta.
8. Faça a validação antes de divulgar à equipe e confirme que não há implantações administrativas antigas abertas como proprietário a visitantes anônimos. Nunca publique o helper temporário.

## Escopo
Usuários Administrador/Comum: ambos operam agenda, solicitações e histórico operacional; só administrador altera configurações, categorias, modelos e usuários. Criação/edição/inativação e redefinição de senha. Alteração da própria senha para ambos. Histórico sem credenciais. Conta proprietária mantém acesso de edição ao projeto e à planilha. Contas comuns não precisam compartilhar planilha nem ter conta Google.
Solicitações: e-mail institucional verificado por código; pedidos pendentes não bloqueiam horários; Recepção aprova, recusa ou propõe até três alternativas; aprovar grava reserva, solicitação e histórico em uma operação atômica sob o mesmo lock das demais reservas. E-mail usa MailApp e os modelos existentes; falha de envio não desfaz a decisão e fica registrada. Alternativas ainda exigem retorno manual à Recepção e confirmação explícita do novo horário. Link de acompanhamento/aceite automático, reenvio de falha, avisos automáticos de edição/cancelamento de reservas e recuperação autônoma de senha ficam para próxima etapa. Não há push; contagem de pendências atualiza a cada minuto enquanto sistema aberto.
Verificação de e-mail limitada a 25 envios por dia no aplicativo, 3 por endereço em janela de cache, 5 tentativas por código e validade 15 minutos. Cotas Google podem reduzir a disponibilidade. O formulário não deve receber dados clínicos.
Nenhuma nova aba nem alteração de reservas reais durante a implantação. Testes simulados não substituem a validação real ou revisão de segurança.

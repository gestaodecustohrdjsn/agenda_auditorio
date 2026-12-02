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

Código em [backend/admin](backend/admin/). Siga [a implantação administrativa](backend/admin/SETUP.md), em projeto Apps Script separado. A consulta pública existente continua somente leitura. A rota independente /admin/ do GitHub Pages aponta para a implantação administrativa autenticada. A implantação foi informada pelo responsável; a autenticação e a gravação real ainda precisam de teste de aceite em conta autorizada. Testes simulados: autorização, criação, sobreposição, adjacência, alteração de versão, cancelamento, auditoria, texto literal e datas. Nenhum dado real foi criado nesta etapa.

## Versão 0.2.3 — Refinamentos visuais

Calendários com pontos coloridos de ocupação (verde abaixo de 1/3, amarelo de 1/3 a menos de 2/3, vermelho a partir de 2/3 do dia), grade administrativa com intervalos de 15, 30 e 60 minutos, cards compactos para eventos curtos, perfil no cabeçalho e sem links entre portais. Novas reservas não pedem setor e têm privacidade desmarcada por padrão. Setores antigos e privacidade das reservas existentes são preservados. Avisos de erro continuam visíveis, sem mensagem de sincronização bem-sucedida. A configuração global tema_publico permanece inalterada. Para atualizar a administração v0.2.2, substituir apenas backend/admin/Code.gs no editor e publicar uma nova versão na implantação existente.

## Versão 0.2.4 — Conflitos e consulta real

A Recepção lista todas as reservas conflitantes com o intervalo escolhido, inclusive em outros dias, e verifica novamente sob lock na gravação. Consulta pública sem demonstração, com atualização automática, calendário e status atual independente da data navegada; sem gravações ou dados pessoais. O backend público existente continua somente leitura e respeita a configuração tema_publico e a privacidade dos eventos. A solicitação on-line e os e-mails ainda não estão habilitados. Testes simulados não confirmam a disponibilidade da implantação externa.

## Versão 0.3.0 — Histórico e configurações

Agenda, histórico de reservas (incluindo canceladas), movimentações com comparação antes/depois, filtros e paginação; parâmetros gerais, categorias com cores e ativação, sete modelos de e-mail com variáveis e prévia, consulta de acessos autorizados. Configurações restritas a administradores (MANAGER_EMAILS opcional, padrão: primeiro ADMIN_EMAILS). Gravações com lock, detecção de alterações concorrentes e auditoria. Mantida a arquitetura de planilha privada e API pública somente leitura. Fim do dia exibido como 23:59 nos dois portais sem alterar os cálculos. Envio de mensagens e solicitações ainda não habilitados. Testes simulados das operações de gerenciamento passaram; implantação administrativa e testes em navegador ainda necessários.

## Versão 0.4.0 — Acesso próprio e solicitações

Login por usuário e senha, sessões, perfis Administrador e Comum, cadastro e desativação de usuários. Central de solicitações verificadas por e-mail institucional; aprovação atômica, recusa e propostas alternativas com comunicação MailApp. Implantação exige migração de identidade e inicialização privada: siga [SETUP.md](backend/admin/SETUP.md) (seção v0.4.0). Não publicar código anterior em modo anônimo como proprietário. O formulário público está na rota ?view=solicitar do Apps Script administrativo; o botão no GitHub Pages será conectado após validação da nova implantação. Testes simulados passaram; sem envio real de e-mails, sem criação de contas reais ou mudanças na planilha nesta etapa.

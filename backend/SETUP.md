# Implantação da fundação — v0.1

A planilha do projeto permanece privada. O script deve ser vinculado a ela. Não publique a planilha nem use "Publicar na Web".

1. Abra a planilha do projeto e clique em Extensões > Apps Script.
2. Copie o conteúdo de `backend/Code.gs` para o arquivo Code.gs (substitua o exemplo vazio). Salve.
3. Selecione a função `configurarBase` no menu superior e clique em Executar. Autorize somente se estiver na conta proprietária esperada. A função vincula a planilha ativa e ajusta o fuso.
4. Em Implantar > Nova implantação, selecione Aplicativo da Web. Executar como: eu. Quem pode acessar: Qualquer pessoa (se a política institucional permitir). A publicação é SOMENTE para consulta pública, com campos reduzidos. Não use o acesso anônimo para administração.
5. Copie o endereço de aplicativo da web terminado em /exec. Abra-o com ?action=health; deve aparecer ok:true. Envie apenas a URL /exec ao responsável pelo desenvolvimento para configurar js/config.js.
6. No GitHub, abra Settings > Pages, Source: Deploy from a branch, branch main, /(root), Save. Aguarde a publicação e teste index.html.

## Segurança e limitações
- API pública somente GET; não possui endpoint para alterar reservas. Não coloque dados ou credenciais no repositório.
- Temas ficam ocultos por padrão. Eventos com privado diferente de NAO não revelam categoria nem tema.
- Agenda administrativa neste estágio é uma demonstração volátil, sem autenticação e sem conexão com dados privados. Não inserir dados reais.
- Solicitações, notificações, QR Code, comprovantes e autenticação serão implementados em etapas posteriores.
- PWA contém manifesto e service worker; instalação depende de navegador e dos testes após hospedagem. Nenhuma resposta da API fica em cache.
- Não utilizar em produção antes de testar permissões, datas atravessando meia-noite, concorrência, e-mail e recuperação de falhas.
- Horário oficial America/Campo_Grande. Datas da base em ISO 8601 com offset ou UTC; nunca usar texto ambíguo como 03/12/26 09:00.

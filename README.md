# Arquivo

Pequena aplicação web (PWA) para consultar e acrescentar documentos guardados em duas nuvens:

- **Trabalho**: uma pasta do OneDrive de uma conta Microsoft 365 da organização;
- **Pessoal**: uma pasta do Google Drive de uma conta Google pessoal.

Funciona no iPhone, no Android, no tablet e no computador. No telemóvel pode ser instalada no ecrã principal como uma app.

## Como funciona e porque é segura

- A app é só HTML, CSS e JavaScript, sem servidor próprio e sem base de dados. Este repositório contém **apenas o código**: nenhum documento passa por aqui.
- O início de sessão é feito nas páginas oficiais da Microsoft e da Google, com a verificação em dois passos de cada conta. A app nunca vê nem guarda palavras-passe.
  - Microsoft: OAuth 2.0 com código de autorização e PKCE (aplicação de página única).
  - Google: OAuth 2.0 para aplicações de browser, com acesso que expira ao fim de uma hora.
- Os documentos vão directamente do OneDrive / Google Drive para o dispositivo e vice-versa.
- A sessão fecha-se sozinha após 15 minutos sem utilização (ajustável em `config.js`), e o botão «Terminar sessão» revoga o acesso.
- Política de segurança de conteúdo (CSP) restrita: a página só pode falar com a Microsoft e com a Google.
- O service worker guarda apenas os ficheiros da própria app, nunca documentos.

## Configuração

Os identificadores em `config.js` são públicos por natureza: não são segredos e não dão acesso a nada sem o início de sessão do dono das contas.

1. **Microsoft (Entra ID)**: registar uma aplicação de inquilino único, plataforma «Aplicação de página única» com o endereço desta app como URI de redireccionamento, e permissões delegadas do Microsoft Graph `User.Read` e `Files.ReadWrite`. Copiar o *ID da aplicação* e o *ID do diretório (inquilino)* para `config.js`. Se a organização não permitir o consentimento dos utilizadores, um administrador tem de aprovar a aplicação.
2. **Google Cloud**: criar um projecto, activar a *Google Drive API*, configurar o ecrã de consentimento OAuth e criar um cliente OAuth do tipo «Aplicação Web», com a origem (`https://<utilizador>.github.io`) e o URI de redireccionamento (o endereço desta app). Copiar o *ID de cliente* para `config.js`.
3. Indicar em `config.js` o nome das pastas de topo (por omissão, `Arquivo Digital` e `Arquivo Pessoal`).

Para ver a interface sem contas, abrir a app com `?demo` no fim do endereço.

## Instalar no iPhone

Abrir o endereço no Safari → botão Partilhar → «Adicionar ao ecrã principal».

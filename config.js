// Configuração da app Arquivo.
// Estes identificadores são públicos por natureza: dizem à Microsoft e à Google
// qual é a app que pede o início de sessão. Não são palavras-passe nem chaves secretas.
window.ARQUIVO_CONFIG = {
  microsoft: {
    clientId: 'COLOCAR_ID_DA_APP_MICROSOFT',
    tenant: 'a064aa41-8abd-46a7-b5ee-244142d2de93',
    root: 'Arquivo Digital',
    label: 'Trabalho',
    service: 'OneDrive'
  },
  google: {
    clientId: '707022312085-g0t6imq0dlsdl24ffeodhfb4tdanditi.apps.googleusercontent.com',
    root: 'Arquivo Pessoal',
    label: 'Pessoal',
    service: 'Google Drive'
  },
  // A sessão fecha-se sozinha ao fim destes minutos sem utilização.
  lockMinutes: 15
};

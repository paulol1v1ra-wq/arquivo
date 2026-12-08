// Configuração da app Arquivo.
// Estes identificadores são públicos por natureza: dizem à Microsoft e à Google
// qual é a app que pede o início de sessão. Não são palavras-passe nem chaves secretas.
window.ARQUIVO_CONFIG = {
  microsoft: {
    clientId: 'COLOCAR_ID_DA_APP_MICROSOFT',
    tenant: 'COLOCAR_ID_DO_INQUILINO',
    root: 'Arquivo Digital',
    label: 'Trabalho',
    service: 'OneDrive'
  },
  google: {
    clientId: 'COLOCAR_ID_DO_CLIENTE_GOOGLE',
    root: 'Arquivo Pessoal',
    label: 'Pessoal',
    service: 'Google Drive'
  },
  // A sessão fecha-se sozinha ao fim destes minutos sem utilização.
  lockMinutes: 15
};

# Ligar a agenda ao Excel no OneDrive pessoal

A agenda guarda as alterações em JSON anual, na pasta própria da aplicação no OneDrive pessoal. Os ficheiros Excel anteriores continuam legíveis para a transição e não são substituídos.

## 1. Publicar a aplicação em HTTPS

O início de sessão Microsoft exige que a aplicação seja aberta num endereço web seguro. O ficheiro aberto diretamente como `file:///...` não é suficiente.

1. No GitHub, vai a **Settings → Pages** e escolhe **Deploy from a branch**. Seleciona o ramo aprovado e a pasta **/(root)**.
2. A raiz inclui `index.html`, `onedrive-sync.js` e `xlsx-worker.js`. Mantém os três ficheiros juntos.
3. Abre o endereço HTTPS indicado pelo GitHub Pages, normalmente `https://luisapereira8.github.io/Peartree/`. Usa sempre esse endereço, incluindo a barra final.

O alojamento só serve os ficheiros da interface. A agenda e o Excel permanecem no teu navegador e no teu OneDrive.

Se já sincronizas no endereço antigo, confirma primeiro que os dados estão no OneDrive. Mantém o mesmo Client ID e a mesma conta Microsoft; adiciona o novo endereço em **Authentication → Single-page application** sem remover o anterior antes de testar. Os dados guardados só no navegador não passam automaticamente para outro domínio. Não coloques dados de clientes nem credenciais neste repositório.

## 2. Registar uma aplicação Microsoft

1. Abre o [Microsoft Entra admin center](https://entra.microsoft.com/) e entra com uma conta Microsoft.
2. Vai a **Identity → Applications → App registrations → New registration**.
3. Dá um nome à aplicação, por exemplo `A minha agenda de consultas`.
4. Em tipos de conta, escolhe **Personal Microsoft accounts only**.
5. Regista a aplicação.
6. Em **Authentication → Add a platform → Single-page application (SPA)**, adiciona o endereço HTTPS publicado. O endereço tem de coincidir exatamente com o que usas para abrir a agenda.
7. Em **API permissions**, confirma/adiciona as permissões delegadas `User.Read` e `Files.ReadWrite.AppFolder`.
8. Copia o **Application (client) ID** da página Overview. Não cries nem uses um client secret numa aplicação de navegador.

A permissão `Files.ReadWrite.AppFolder` limita o acesso do programa à pasta própria da aplicação no OneDrive, em vez de dar acesso geral aos teus ficheiros. A Microsoft documenta esta permissão para contas pessoais.

## 3. Ligar o OneDrive na agenda

1. Abre o endereço publicado da agenda.
2. No menu **OneDrive**, escolhe **Iniciar sessão** e entra com a conta Microsoft que tem os dados.
3. A agenda verifica e guarda alterações automaticamente. Confirma as contagens antes de deixar de usar a versão anterior.
4. Para trocar ou terminar a sessão, usa o mesmo menu. O ID de aplicação já está configurado no código.

## Notas importantes

- Faz a primeira ligação no navegador que contém os dados certos da agenda.
- A sincronização desta versão substitui o conteúdo completo do livro dedicado; não a uses com um Excel existente que contenha folhas ou formatação que queiras preservar.
- Se dois dispositivos alterarem consultas diferentes, a sincronização combina as alterações. Se a mesma consulta for alterada nos dois, a aplicação pergunta se queres manter a versão deste dispositivo ou a versão do OneDrive.
- Não publiques nem partilhes o link do site sem autenticação Microsoft configurada. O Client ID é identificador público; não é uma palavra-passe.

## Documentação oficial

- [API Excel no Microsoft Graph e suporte de armazenamento](https://learn.microsoft.com/en-us/graph/api/resources/excel?view=graph-rest-1.0)
- [Pasta de aplicação no OneDrive](https://learn.microsoft.com/en-us/graph/onedrive-sharepoint-appfolder)
- [Permissões API do Microsoft Graph](https://learn.microsoft.com/en-us/graph/permissions-reference)
- [Registar uma aplicação Microsoft](https://learn.microsoft.com/en-us/graph/auth-register-app-v2)
- [Descarregar o conteúdo de um ficheiro](https://learn.microsoft.com/en-us/graph/api/driveitem-get-content?view=graph-rest-1.0)
- [Criar/substituir o conteúdo de um ficheiro](https://learn.microsoft.com/en-us/graph/api/driveitem-put-content?view=graph-rest-1.0)

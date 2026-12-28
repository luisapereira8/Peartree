# Agenda no OneDrive: transição para JSON

A agenda verifica o OneDrive no arranque, ao voltar à página, ao recuperar a ligação e a cada 20 segundos com a página visível. As alterações sincronizam automaticamente. Se a Microsoft precisar de autenticação, usa **Iniciar sessão** no aviso. Sem rede, a agenda identifica a cópia local como potencialmente desatualizada.

1. Fecha as versões antigas e confirma que todas as alterações estão no OneDrive. Conserva os ficheiros Excel e o PDC anteriores.
2. Na versão JSON revista, inicia sessão com a mesma conta Microsoft e usa **OneDrive → Importar cópia JSON** uma vez. Confirma as contagens. Não importes uma cópia antiga se houve alterações depois de a exportar. A importação não substitui ficheiros JSON ativos.
3. Os ficheiros ativos são Agenda-Consultas-AAAA.json na pasta existente da aplicação no OneDrive. O Excel anterior fica intacto; não uses simultaneamente a versão antiga do site depois da transição.
4. Confirma as contagens e compara algumas consultas em dois dispositivos. Nunca guardes a cópia de migração, consultas ou credenciais no GitHub.

# Nosso Saldo

App de celular e computador (PWA) que mostra o extrato da Ajuda de Custo lendo, ao vivo, a planilha
**2026 Controle de despesas.xlsx** no OneDrive, aba **Ticket Kissila**, bloco do mês atual, coluna **Compras**.

- Saldo = R$ 5.900 − soma da coluna Compras do mês (a mesma fórmula da planilha, célula do saldo do bloco).
- Valores negativos na coluna (ex.: "Sobra mês anterior") aparecem como **Entrada**; os positivos como **Saída**.
- O histórico inclui até 3 meses anteriores, para os filtros de 15, 30, 60 e 90 dias.
- O app busca a planilha sozinho sempre que é aberto ou volta para a tela. Sem internet, mostra o último saldo salvo.

## Configuração (uma vez só)

### 1. Publicar o site (GitHub Pages)
1. No repositório, vá em **Settings > General > Danger Zone > Change visibility** e deixe **Public**
   (o código não tem senha nem dado da planilha; os dados só chegam depois do login Microsoft).
2. Vá em **Settings > Pages**, em *Source* escolha **Deploy from a branch**, branch **main**, pasta **/ (root)** e salve.
3. Em 1 ou 2 minutos o endereço aparece no topo da página, algo como
   `https://gabrieldebarrosrangel-gif.github.io/nosso-saldo/`.

### 2. Cadastrar o app na Microsoft (para o login)
A Microsoft só permite cadastrar apps dentro de um diretório (Entra ID). O caminho mais simples é usar sua conta de trabalho:
1. Abra <https://entra.microsoft.com> com a conta da empresa e vá em **Identidade > Aplicativos > Registros de aplicativo > Novo registro**.
   (Se aparecer que você não tem permissão, crie uma conta gratuita do Azure com sua conta pessoal em <https://azure.microsoft.com/free> e faça o mesmo por lá.)
2. Nome: `Nosso Saldo`.
3. Tipos de conta: **Somente contas pessoais da Microsoft**.
4. URI de redirecionamento: plataforma **Aplicativo de página única (SPA)**, endereço do passo 1.3 (com a barra no fim).
5. Clique em **Registrar** e copie o **ID do aplicativo (cliente)**.
6. Em **Permissões de API**, confira se há **Microsoft Graph > Files.Read.All (delegada)**; se não houver, adicione.

### 3. Link da planilha
No OneDrive, clique com o botão direito na planilha > **Compartilhar** > **Copiar link**.
Se sua esposa vai entrar com a conta Microsoft dela, compartilhe a planilha com o e-mail dela (só visualização).

### 4. Preencher `config.js`
Coloque o ID do passo 2.5 em `clientId`. **Não** coloque o link da planilha no repositório (ele é público):
o app pede o link na primeira vez em cada aparelho e guarda só nele. Envie o link para sua esposa por mensagem.

## Instalar
- **Android (Chrome):** abra o endereço, menu ⋮ > **Instalar app** (ou *Adicionar à tela inicial*).
- **iPhone (Safari):** botão Compartilhar > **Adicionar à Tela de Início**.
- **Computador (Chrome ou Edge):** ícone de instalar na barra de endereço.

Na primeira vez, toque em **Entrar com Microsoft**. Depois disso o login fica salvo no aparelho.

## Virada de ano
Em janeiro, quando existir a planilha de 2027, troque o link em `config.js` (ou o caminho em `filePath`).

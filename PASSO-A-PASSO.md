# Inventário da igreja — como colocar no ar

O aplicativo tem duas partes:

- **O site** (pasta `site`), que fica no GitHub Pages. É o que os líderes abrem no celular.
- **A Planilha Google** (arquivo `apps-script/Codigo.gs`), que guarda os itens. As fotos ficam numa pasta do seu Google Drive.

Funciona em Android e iPhone pelo navegador (Chrome ou Safari), e pode ser instalado na tela inicial como um aplicativo.

---

## Parte 1 — Planilha Google (faça uma vez, com a conta Google da igreja)

1. Acesse https://sheets.new e dê um nome à planilha, por exemplo **Inventário da igreja**.
2. No menu, clique em **Extensões → Apps Script**.
3. Apague todo o código que aparecer e cole o conteúdo inteiro do arquivo `apps-script/Codigo.gs`.
4. Na linha `const CODIGO_ACESSO = 'TROQUE-ESTE-CODIGO';`, troque `TROQUE-ESTE-CODIGO` por um código que você vai passar aos líderes (ex.: `sudoeste2027`). Mantenha as aspas.
5. Clique no ícone de disquete (**Salvar**).
6. Clique em **Implantar → Nova implantação**.
   - Na engrenagem ao lado de "Selecione o tipo", escolha **App da Web**.
   - **Executar como:** Eu.
   - **Quem pode acessar:** Qualquer pessoa.
   - Clique em **Implantar**.
7. O Google vai pedir autorização. Clique em **Autorizar acesso**, escolha a conta e, na tela "O Google não verificou este app", clique em **Avançado → Acessar (não seguro)** e depois em **Permitir**. Isso é normal para scripts próprios.
8. Copie a **URL do app da Web** (termina em `/exec`) e envie para o Claude, ou cole no arquivo `site/config.js`.

> Sempre que alterar o código do script depois, use **Implantar → Gerenciar implantações → editar (lápis) → Versão: Nova versão → Implantar**. Assim a URL continua a mesma.

## Parte 2 — GitHub (o Claude faz, depois do seu login)

O Claude precisa que você entre na sua conta do GitHub uma vez neste computador. No terminal, rode:

```
gh auth login
```

Escolha **GitHub.com → HTTPS → Login with a web browser**, copie o código que aparecer e confirme no navegador.

Depois disso o Claude cria o repositório, envia os arquivos e liga o GitHub Pages. O endereço do site vai ser parecido com `https://SEU-USUARIO.github.io/inventario-igreja/`.

## Parte 3 — Passar para os líderes

Envie para cada líder:

- o endereço do site;
- o código de acesso;
- este lembrete:

> Abra o link no **Chrome** (Android) ou no **Safari** (iPhone).
> Para ter o ícone na tela: Android → menu ⋮ → **Instalar app** ou **Adicionar à tela inicial**; iPhone → botão Compartilhar → **Adicionar à Tela de Início**.
> Na primeira vez, digite seu nome e o código de acesso.

## Onde ficam os dados

- **Itens:** na aba **Itens** da planilha. Cada item é uma linha, com os campos na ordem do sistema.
- **Fotos e notas:** na pasta **Inventário da igreja - Fotos** do seu Drive, com uma subpasta por item ("Nº 12 - Mesa de madeira…").
- **Excel:** na planilha, use **Arquivo → Fazer download → Microsoft Excel**, ou o botão **Exportar Excel** dentro do aplicativo.

## Segurança — o que saber

- Quem tiver o endereço **e** o código pode cadastrar, editar e excluir itens. Para cortar o acesso de todos, troque o código no script e publique uma nova versão (Parte 1, observação).
- As fotos ficam visíveis para quem tiver o link de cada uma (é assim que o aplicativo consegue mostrá-las). Os links não aparecem em lugar nenhum público.
- Itens excluídos saem da planilha, e a pasta de fotos vai para a lixeira do Drive, de onde pode ser restaurada por 30 dias.
- A planilha tem histórico de versões (**Arquivo → Histórico de versões**), caso alguém apague algo por engano.

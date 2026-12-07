# Eficácia de fungicidas: módulo soja (versão web estática)

Migração do app Shiny (`app.R`, versão 11) para HTML + JavaScript puro. Não precisa de servidor:
o navegador baixa `dados3.xlsx`, lê a planilha com a biblioteca [SheetJS](https://sheetjs.com)
e aplica a mesma transformação que o R fazia.

## Arquivos

```
index.html      interface (mesmos campos, cards, legenda e referência do app Shiny)
css/style.css   tema (cores do bslib: fundo #eef5f0, texto #153a1d, primária #2e7d32)
js/etl.js       leitura e transformação da planilha (equivale a ler_e_transformar())
js/app.js       filtros, ordenação e montagem dos cards (equivale ao server)
dados3.xlsx     a planilha de dados
rft.png         logo — copie o seu arquivo para esta pasta (se faltar, a imagem some sem erro)
```

## Publicar no GitHub Pages

1. Crie um repositório no GitHub (ex.: `fungicidas-soja`). Pode ser público; o Pages gratuito exige repositório público.
2. Envie todos os arquivos desta pasta para a raiz do repositório, mantendo as pastas `css/` e `js/`
   (pelo site: **Add file → Upload files** e arraste a pasta inteira). Inclua o `rft.png`.
3. No repositório, vá em **Settings → Pages**.
4. Em **Build and deployment**, escolha **Source: Deploy from a branch**, branch **main**, pasta **/ (root)** e clique **Save**.
5. Em um ou dois minutos o site fica em `https://SEU-USUARIO.github.io/fungicidas-soja/`.

## Atualizar os dados

Basta substituir `dados3.xlsx` no repositório (mesmo nome, mesmas colunas). O site lê a planilha a cada acesso,
então a atualização aparece assim que o GitHub republicar (cerca de 1 minuto). Se o navegador mostrar a versão
antiga, recarregue com Ctrl+F5.

A planilha precisa ter a aba `Página1` (ou os dados na primeira aba) com as colunas
`MOA`, `Ingrediente ativo (%)`, `Nome comercial`, `Nome`, `Dose Registrada (kg ou L/ha)`,
`Dose avaliada (kg ou L/ha)` e as doenças (`Ferrugem-asiática`, `Mancha-alvo`, `DFC`, `Oídio`,
`Mofo-branco`, `Podridão de grãos`). Espaços sobrando no nome das colunas são ignorados.

## Testar no computador

Abrir o `index.html` com duplo clique não funciona direito, porque o navegador bloqueia a leitura do
`.xlsx` em `file://` (nesse caso a página mostra um botão para escolher a planilha manualmente).
Para testar igual ao site, rode um servidor local na pasta:

```
python -m http.server 8000
```

e abra `http://localhost:8000`.

## O que foi mantido do app.R

- Aba `Página1` (ou a primeira), dose com vírgula decimal, `ingrediente (Grupo MOA)`,
  produtos agrupados pela chave normalizada de `Nome`/`Nome comercial` (minúsculas, sem acento).
- Classes compostas como `B-MB` viram dois badges; `NR` e `SI` são descartados.
- Filtro Químico x Biológico (`BM 02` = biológico), busca por nome ou ingrediente ativo,
  caixas de classe de eficácia, ordenação pela melhor classe (E, MB, B, R, F) e depois pelo nome.
- Aviso de Mofo-branco para biológicos, legenda, grupos de fungicidas e referência.

Novidades da versão web: visual novo em cards, tema claro e escuro (botão no topo; a escolha fica salva
no navegador e, na primeira visita, segue o tema do sistema) e layout adaptado para celular.

Uma diferença pequena: a busca agora é por texto simples. No Shiny ela era expressão regular,
então digitar `+` ou `(` dava erro; aqui funciona normalmente.

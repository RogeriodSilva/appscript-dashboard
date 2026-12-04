# Dashboard de Vendas v2 (Apps Script)

Web App que lê a planilha de vendas (abas JAN…DEZ, HIERARQUIA, CONFIG) e mostra indicadores, gráficos, a tabela de propostas e as telas de configuração.

## Arquivos

| Arquivo | O que faz |
|---|---|
| `Code.gs` | `doGet`, menu na planilha, permissão (CONFIG › EDITORES + dono do script) |
| `Data.gs` | Leitura das abas de mês, HIERARQUIA e LEGENDA; `getData` com carregamento incremental |
| `Actions.gs` | Gravações: `saveMeta`, `setMark` (marcações), `updateRow` (edição de venda), `addRows` (nova venda e importação), `saveHierarchy` |
| `Index.html` + `Styles.html` | Página e estilos |
| `JsUtil.html` | Chamadas ao servidor, formatação, filtro estilo SQL, popover, modal e painel (fecham ao clicar fora, Esc, foco preso) |
| `JsCharts.html` | Gráficos em SVG |
| `JsApp.html` | Estado, filtro principal, Visão geral e botão de Configuração |
| `JsTable.html` | Tabela de propostas (marcações, funis, colunas, exportação) |
| `Year.gs` | Virada de ano: pasta de backup e `resetYear` (backup + limpeza de JAN a DEZ) |
| `JsConfig.html` | Meta, hierarquia e virada de ano (painel lateral, só para editores) |
| `JsEdit.html` | Modal da venda: edição (duplo clique na tabela) e cadastro manual (Nova venda) |
| `JsImport.html` | Importar planilha: gera o modelo .xlsx com menus suspensos, confere e grava várias vendas |

## Publicar

```powershell
npx @google/clasp push
```

Depois, no editor do Apps Script: **Implantar › Nova implantação › App da Web**.

- Se o script **não** estiver vinculado à planilha, rode uma vez no editor: `setSpreadsheetId('<ID da planilha>')`.
- O manifesto publica como `USER_DEPLOYING` com acesso `DOMAIN`. Ajuste em `appsscript.json` se precisar.
- Quem pode editar (meta, marcações, vendas e hierarquia; o botão Configuração só aparece para essas pessoas): e-mails da coluna EDITORES da aba CONFIG e o dono do script. Os outros ficam em modo leitura.

## Carregamento incremental

Cada mês, a hierarquia e a legenda têm uma versão (hash do conteúdo). O navegador guarda os dados e as versões no `localStorage` e, ao atualizar (botão, a cada 2 min ou ao voltar para a aba), manda as versões que tem: o servidor devolve só o que mudou. As gravações devolvem só o mês ou a hierarquia alterados.

## LEGENDA (marcações)

O dashboard procura uma aba chamada `LEGENDA` ou uma célula escrita `LEGENDA` em qualquer aba. Abaixo dela, cada linha com cor de fundo vira uma opção, por exemplo:

| LEGENDA | |
|---|---|
| PROPOSTA *(fundo verde)* | Valor correto no Tracking |
| OPORTUNIDADE *(fundo amarelo)* | Valor ajustado no MasterCRM |

O tipo (PROPOSTA/OPORTUNIDADE) pode estar na própria linha ou numa linha de título acima. A cor é a do fundo da célula.

## Edição de venda

Duplo clique numa linha da tabela abre a venda. Só os campos alterados são gravados, depois de conferir que a linha ainda tem a mesma venda. RECORRENTE e SAASTIZADO são calculados pela planilha e nunca são sobrescritos; outras células com fórmula também são preservadas, exceto as datas (que podem ter `=TODAY()` no modelo). As listas de opções vêm da aba LISTA e da HIERARQUIA.

## Nova venda e importação

Só para editores, nos botões do topo da tabela de propostas.

- **Nova venda**: o mesmo formulário da edição, com a aba do mês onde gravar. **Salvar** fecha; **Salvar e adicionar outra** limpa o formulário e mantém o mês. Se o GSN ficar vazio, vem do ESN pela HIERARQUIA. Proposta ou oportunidade já existente pede confirmação.
- **Importar planilha**: **Baixar modelo** gera um .xlsx com as abas Dados (as colunas das abas de mês, com os mesmos menus suspensos), Listas (aba LISTA + ESN/GSN da HIERARQUIA), Hierarquia e Instruções. Listas curtas vão escritas na própria regra do menu (funcionam em qualquer programa); listas com mais de 255 caracteres usam um nome definido (ex.: LISTA_ESN) que aponta para a aba Listas. O GSN é uma fórmula (PROCV na aba Hierarquia) preenchida ao escolher o ESN. Ao importar, a pessoa escolhe a aba do mês e envia o arquivo; cada linha é conferida (lista, número, data) e aparece numa prévia: linhas com erro não são gravadas, avisos (proposta repetida, ESN fora do GSN) não impedem.
- Na planilha, a venda entra no fim da aba do mês: primeiro nas linhas de modelo vazias antes de "Subtotais"; se faltar, novas linhas são inseridas dentro da área de dados (as somas dos Subtotais passam a incluí-las), copiando formatação, validação e fórmulas da última linha. RECORRENTE e SAASTIZADO continuam sendo calculados pela planilha.
- O modelo usa a biblioteca ExcelJS (carregada do jsDelivr só quando se clica em Baixar modelo).

## Virada de ano (Configuração)

- **Pasta de backup**: cole o link de uma pasta do Google Drive. Ela precisa estar acessível para a conta que publicou o dashboard (o script roda como essa conta). Fica salva nas propriedades do script.
- **Resetar o ano**: a pessoa digita o ano atual para confirmar. O script cria uma cópia completa da planilha na pasta ("<nome> — backup <ano> (<data hora>)") e só depois apaga as vendas das abas JAN a DEZ e as marcações de cor. Se o backup falhar, nada é apagado.
- Mantém cabeçalhos, fórmulas, menus suspensos, Subtotais, Meta e as abas LISTA, HIERARQUIA e CONFIG. Há uma opção para zerar também as metas.
- O último backup (link, data e quem fez) aparece na Configuração.
- Usa o escopo `https://www.googleapis.com/auth/drive` (DriveApp). Depois do `clasp push`, quem publicou precisa autorizar de novo: abra o editor do Apps Script, rode qualquer função (ex.: `getData`) e aceite, depois crie uma nova versão da implantação.

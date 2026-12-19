# Tomates da Serra · App de pedidos

App para anotar os pedidos de tomate, controlar as colheitas e tirar relatórios de vendas e produção.
Os dados ficam na planilha "Pedidos Tomates da Serra", no Google Sheets.

**Funciona sem internet.** Tudo o que for anotado sem sinal fica guardado no aparelho e vai para a
planilha sozinho quando a conexão volta. Cada pedido tem um ID, então nada é gravado duas vezes.

## Como está organizado

| Pasta | O que tem |
|---|---|
| `apps-script/Codigo.gs` | O código que fica no Apps Script ligado à planilha. Recebe as alterações dos aparelhos e devolve os dados. |
| `app/index.html` | A tela do app (o código-fonte). |
| `docs/` | A versão do GitHub Pages, que pode ser instalada no celular e no tablet e abre sem internet. |
| `scripts/montar_pages.py` | Gera `docs/index.html` a partir de `app/index.html`. |

Os dados dos clientes **não** ficam neste repositório: eles ficam só na planilha e nos aparelhos que usam o app.

## Como abrir

Endereço do app: https://nandapastre.github.io/tomates-da-serra/

Em cada aparelho novo:

1. Abra o **link de configuração** (o endereço do app com `#api=` e o endereço do Apps Script no fim). Ele não fica neste repositório; a Nanda guarda e manda para quem for usar.
2. Digite o PIN.
3. No celular ou tablet, use "Adicionar à tela inicial" para ter o ícone do app.

O endereço do Apps Script sozinho não abre mais o app: ele só responde para quem manda o PIN certo.

## Criar ou trocar o PIN

1. Abra o Apps Script da planilha (Extensões > Apps Script).
2. Clique na engrenagem (Configurações do projeto).
3. Em **Propriedades do script**, adicione a propriedade `PIN` com o código que quiser (use pelo menos 6 números).
4. Salve. Os aparelhos vão pedir o PIN novo na próxima vez que sincronizarem.

Depois de 8 tentativas erradas, o app bloqueia novas tentativas por 15 minutos.

## Mudar o código

1. Tela: edite `app/index.html`, rode `python3 scripts/montar_pages.py` e envie para o GitHub.
2. Planilha: edite `apps-script/Codigo.gs`, cole no Apps Script e publique: Implantar > Gerenciar implantações > lápis > Nova versão.
4. Se mudou algum arquivo da pasta `docs/`, aumente a `VERSAO` em `docs/sw.js` para os aparelhos baixarem a versão nova.

## Planilha

- **Pedidos**: um pedido por linha. A coluna R guarda o ID que o app usa; não apague.
- **Resumo por colheita**: caixas colhidas, o que já foi vendido e quantas bandejas ainda dá para vender.
- **Clientes**: cadastro preenchido sozinho a cada pedido.
- **Relatório mensal**: totais por mês.
- **Configurações**: preços, pesos, mínimo para entrega grátis e taxa de entrega máxima.

# Planilha de Lucro - Mercado Livre

Ferramenta interna de uma loja no Mercado Livre. Lê os anúncios da própria conta pela API oficial e atualiza uma planilha do Excel com preço, estoque, status, tarifa de venda e custos de envio, para calcular o lucro e a margem de cada produto.

- **Usuários:** só o dono da loja.
- **Acesso:** somente leitura. A ferramenta não cria nem altera anúncios, preços ou estoque.
- **Dados:** ficam no computador da loja. Nada é enviado a terceiros.
- **Credenciais:** guardadas no Gerenciador de Credenciais do Windows, fora do código.

## O que ela faz

1. Busca os anúncios da conta (`/users/{id}/items/search` e `/items/bulk`).
2. Consulta o preço de venda, a tarifa e o custo de envio de cada um.
3. Atualiza as linhas pelo código do anúncio e acrescenta os produtos novos.
4. Registra o que mudou na aba Histórico e guarda um backup antes de salvar.

O custo do produto é digitado na planilha e nunca é alterado pela ferramenta.

## Como usar (Windows, Python 3.9 ou mais novo)

Deixe a planilha `Lucro Mercado Livre.xlsx` na mesma pasta, fechada no Excel.

| Arquivo | Para que serve |
|---|---|
| `1_configurar.bat` | Instala as bibliotecas e conecta a conta (só na primeira vez) |
| `2_simular.bat` | Mostra o que mudaria, sem salvar |
| `3_atualizar.bat` | Atualiza a planilha |
| `4_agendar.bat` | Agenda a atualização para todo dia às 8h |

A rotina diária grava o resultado em `rotina_diaria.log`.

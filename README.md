# Automatizador IBOVESPA no Google Planilhas

Projeto em **Google Apps Script** para automatizar uma planilha com a composição atual do **Índice Ibovespa (IBOV)**, cotações via `GOOGLEFINANCE`, Dividend Yield calculado e data do último pagamento de proventos.

A solução foi pensada para uma planilha simples, com atualização rápida e sem uso de ferramentas pagas.

## Objetivo

Manter uma aba do Google Planilhas atualizada com os papéis que compõem o IBOVESPA, trazendo automaticamente:

| Coluna | Informação |
|---|---|
| A | Código do papel |
| B | Nome da ação/empresa |
| C | Tipo do papel |
| D | Cotação atual |
| E | DY calculado |
| F | Data do último pagamento de proventos |

A coluna **Cotação** fica sob controle da própria planilha, usando `GOOGLEFINANCE`. O script **não altera a coluna D**, para evitar problemas de localidade, fórmulas em português e separadores `;`.

## Como funciona

O projeto usa três fontes gratuitas:

1. **B3**  
   Usada para buscar a composição atual do IBOVESPA e os registros de proventos em dinheiro.

2. **GOOGLEFINANCE**  
   Usado diretamente na planilha para buscar a cotação atual do papel.

3. **Yahoo Finance**  
   Usado apenas como fallback gratuito para cotação no cálculo do DY, caso a cotação da planilha ainda não tenha carregado no momento da atualização.

## Estrutura esperada da planilha

Crie uma aba chamada:

```text
IBOVESPA
```

A linha 1 deve conter os cabeçalhos:

```text
Código | Ação | Tipo | Cotação | DY | Data Último Pag
```

A estrutura final deve ficar assim:

| A | B | C | D | E | F |
|---|---|---|---|---|---|
| Código | Ação | Tipo | Cotação | DY | Data Último Pag |

## Fórmula da cotação

A coluna **D** não é controlada pelo script.

Digite manualmente em `D2`:

```excel
=SE(A2="";"";GOOGLEFINANCE(CONCATENAR("BVMF:";A2);"PRICE"))
```

Depois arraste/copie a fórmula para baixo até onde desejar.

O script preserva a coluna D e não apaga, não copia e não sobrescreve essa coluna.

## O que o script atualiza

Quando a rotina é executada, o script:

1. Busca a carteira atual do IBOVESPA na B3.
2. Limpa somente as colunas:
   - `A:C`
   - `E:F`
3. Mantém a coluna `D` intacta.
4. Preenche:
   - Código
   - Ação
   - Tipo
5. Lê a cotação atual da coluna D.
6. Busca os proventos do papel na B3.
7. Calcula o DY.
8. Preenche:
   - DY
   - Data Último Pag

## Como o DY é calculado

O DY não vem pronto de uma fonte externa.

Ele é calculado pelo script com a seguinte lógica:

```text
DY = soma dos proventos pagos nos últimos 12 meses / cotação atual
```

Exemplo:

```text
Cotação atual: R$ 20,00

Proventos pagos nos últimos 12 meses:
R$ 0,30
R$ 0,20
R$ 0,50

Soma dos proventos: R$ 1,00

DY = 1,00 / 20,00
DY = 0,05
DY = 5,00%
```

## Observação importante sobre o DY

Este DY é um **indicador prático**, não uma métrica oficial de valuation.

Ele serve principalmente para identificar:

- se o papel possui histórico recente de pagamento;
- se houve pagamento de proventos;
- qual foi a data mais recente de pagamento;
- se vale conferir manualmente o papel antes de uma análise mais detalhada.

O valor pode ser diferente do DY exibido em sites como Fundamentus, Status Invest, bancos ou corretoras, pois cada fonte pode usar metodologia, janela temporal, cotação de referência e ajustes próprios.

## Data Último Pag

A coluna **Data Último Pag** é preenchida a partir dos registros de proventos encontrados na B3.

O script busca a maior data de pagamento válida, considerando apenas pagamentos já realizados quando a configuração abaixo está como `false`:

```javascript
considerarPagamentosFuturos: false
```

Se quiser considerar também pagamentos futuros já anunciados, altere para:

```javascript
considerarPagamentosFuturos: true
```

## Como instalar

1. Abra sua planilha no Google Planilhas.
2. Crie ou confirme a aba chamada `IBOVESPA`.
3. Configure os cabeçalhos na linha 1.
4. Digite a fórmula de cotação em `D2`.
5. Vá em:

```text
Extensões > Apps Script
```

6. Apague o conteúdo padrão.
7. Cole o conteúdo do arquivo `Code.gs`.
8. Clique em **Salvar**.
9. Volte para a planilha.
10. Recarregue a página.
11. Use o menu:

```text
IBOVESPA > Atualizar carteira, DY e proventos
```

Na primeira execução, o Google pedirá autorização para o script.

## Menu criado na planilha

Depois de instalado, o script cria um menu chamado **IBOVESPA** com as opções:

| Opção | Função |
|---|---|
| Atualizar carteira, DY e proventos | Atualiza a carteira do IBOVESPA, DY e data do último pagamento |
| Testar B3 proventos com ABEV3 | Faz um teste usando ABEV3 |
| Diagnosticar proventos ABEV3 | Exibe nos registros os campos brutos retornados pela B3 |
| Criar atualização diária | Cria um gatilho diário de atualização |
| Remover atualização diária | Remove o gatilho diário |

## Atualização diária automática

Para criar uma atualização automática diária:

```text
IBOVESPA > Criar atualização diária
```

O script criará um gatilho para rodar uma vez por dia, aproximadamente às 8h.

Para remover:

```text
IBOVESPA > Remover atualização diária
```

## Cuidados e limitações

- Esta solução depende de endpoints públicos usados pelas páginas da B3.
- Esses endpoints podem mudar sem aviso.
- A coluna de cotação depende do `GOOGLEFINANCE`, que pode ter atraso ou indisponibilidade temporária.
- O Yahoo Finance é usado apenas como fallback gratuito para cotação no cálculo do DY.
- O DY calculado é aproximado e serve como triagem.
- Esta planilha não substitui consulta oficial aos comunicados das empresas, documentos da B3 ou análise financeira detalhada.

## Não é recomendação de investimento

Este projeto tem finalidade educacional, informativa e operacional.

Ele não representa recomendação de compra, venda ou manutenção de ativos financeiros.

Antes de tomar qualquer decisão de investimento, consulte fontes oficiais e, se necessário, um profissional habilitado.

## Estrutura do repositório

```text
.
├── Code.gs
├── README.md
└── .gitignore
```

## Licença

Defina a licença antes de publicar como projeto aberto. Sugestões comuns:

- MIT
- Apache 2.0
- GPLv3

Caso não tenha certeza, mantenha sem licença até escolher conscientemente.

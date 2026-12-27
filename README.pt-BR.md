# Controle de Razão e Balancete

[![tests](https://github.com/FabioFerreiraFSF/ledger_n_trial-control/actions/workflows/tests.yml/badge.svg)](https://github.com/FabioFerreiraFSF/ledger_n_trial-control/actions/workflows/tests.yml) ![Python](https://img.shields.io/badge/python-3.10%2B-blue) ![License: MIT](https://img.shields.io/badge/license-MIT-green)

[English](README.md) | **Português**

**Revise o fechamento do mês em minutos, e não linha por linha.** Esta ferramenta em Python lê os PDFs de balancete e razão que a contabilidade envia todo mês. Ela monta planilhas Excel que mostram o que mudou, como cada conta variou e quais lançamentos parecem estar na conta errada.

![Controle mensal, janeiro a Dezembro, gerado com os dados fictícios](docs/monthly_control.png)

> Esta é uma versão genérica e limpa de uma ferramenta que uso em produção em um grupo de serviços financeiros. Todas as empresas, pessoas e valores deste repositório são fictícios.

## O problema

Muitas empresas terceirizam a contabilidade e recebem os relatórios em PDF. O financeiro precisa responder a três perguntas no olho, todo mês:

1. O contador mandou uma nova versão de março. **O que mudou?**
2. O marketing dobrou em abril. **Quais contas variaram, e quanto?**
3. A conta de telefone foi parar em Softwares. **Que outros lançamentos estão na conta errada?**

## O que ela faz

| Função | Entrada | Resultado |
| --- | --- | --- |
| 1. Comparar versões | Dois balancetes do mesmo mês | Relatório com cada conta incluída, excluída ou alterada |
| 2. Controle mensal | Um ou mais balancetes | Uma planilha por empresa e ano: uma coluna por mês, com setas, Δ % e totais, além de uma DRE |
| 3. Controle do razão | Um ou mais razões | Todos os lançamentos do ano, três alertas de classificação e uma lista de pendências |

Todos os rótulos do Excel são bilíngues, em inglês e português. Assim, a mesma planilha serve para o contador local e para uma matriz no exterior.

<details>
<summary>Imagem: comparação de duas versões de março</summary>

![Comparação de duas versões do mesmo mês](docs/comparison.png)

</details>

### Todos os meses lado a lado

Nas abas de controle, DRE e variações, as colunas de Δ % são agrupadas. Clique no **1** acima das colunas para ocultar todas e ver os meses lado a lado, e no **2** para mostrá-las de novo. A próxima execução mantém a sua escolha.

<details>
<summary>Imagem: o ano completo com as colunas de Δ % ocultas</summary>

![Controle mensal com os doze meses lado a lado](docs/monthly_control_all_months.png)

</details>

### DRE

A planilha mensal tem uma segunda visão dos mesmos números: as contas de resultado organizadas da receita bruta ao resultado líquido, com EBITDA. Cada valor é uma fórmula ligada à aba de controle, e uma linha de conferência prova que as duas dão o mesmo resultado. A estrutura é uma lista em [`config.py`](ledger_trial_control/config.py).

![DRE com as colunas de Δ % ocultas](docs/income_statement.png)

### Os três alertas do razão

| Alerta | Exemplo colocado nos dados fictícios |
| --- | --- |
| Mesmo fornecedor em contas diferentes | Corridas da MetroCab em Viagens, e não em Conduções |
| Histórico parecido em contas diferentes | Café do escritório em Material de Escritório, e não em Copa |
| Lançamento recorrente ausente | A empresa de limpeza, cobrada todo mês, não aparece em maio |

![Pendências encontradas nos dados fictícios](docs/ledger_issues.png)

Cada pendência tem uma situação, mantida em todas as execuções:

- **Aberto**: encontrada pelo programa, aguardando revisão.
- **Resolvido**: definida pelo programa quando o razão corrigido é processado e o lançamento não está mais lá.
- **Aceito**: definida por você quando o lançamento está certo. A pendência sai dos alertas, e sua observação é mantida.

```mermaid
flowchart LR
    A[PDF do razão] --> B[O programa acha<br/>a pendência: Aberto]
    B --> C{O lançamento<br/>está certo?}
    C -->|sim| D[Você muda<br/>para Aceito]
    C -->|não| E[O contador corrige<br/>e exporta o mês de novo]
    E --> F[O novo PDF<br/>substitui o mês]
    F --> G[A pendência vira<br/>Resolvido]
```

## Como testar (2 minutos, sem dados reais)

Requer Python 3.10 ou mais recente.

```bash
git clone https://github.com/FabioFerreiraFSF/ledger_n_trial-control.git
cd ledger_n_trial-control
python -m venv .venv
.venv\Scripts\activate          # Windows  (macOS/Linux: source .venv/bin/activate)
pip install -r requirements.txt
python -m ledger_trial_control demo
```

A demonstração roda as três funções com um ano completo (janeiro a dezembro de 2026) da empresa fictícia **Northwind Advisory Group** e depois processa um março corrigido, para mostrar duas pendências sendo resolvidas. Os resultados ficam em `demo_output/controls/` e `demo_output/reports/`.

```
--- 3. Ledger control
  Issues: 10 open, 0 accepted, 0 resolved
--- 4. The accountant corrected one month: process it again
  2026-03: month replaced (5 accounts changed)
  Issues: 8 open, 0 accepted, 2 resolved
```

## Uso no dia a dia

Inicie o programa e coloque os PDFs na pasta da função desejada:

```bash
python -m ledger_trial_control
```

```
workspace/
├── inbox/
│   ├── 1_compare_versions/     <- dois PDFs do mesmo mês
│   ├── 2_monthly_control/      <- balancetes
│   └── 3_ledger_control/       <- razões, um mês por PDF
├── controls/                   <- as planilhas (e backup/)
├── reports/                    <- comparações de versões
├── processed/                  <- PDFs já lidos
└── errors/                     <- PDFs recusados, com o motivo em error.txt
```

Ou execute uma função por vez:

```bash
python -m ledger_trial_control compare marco_v1.pdf marco_v2.pdf
python -m ledger_trial_control monthly janeiro.pdf fevereiro.pdf
python -m ledger_trial_control ledger  razao_janeiro.pdf
python -m ledger_trial_control rebuild      # aplica uma situação ou um limite alterado no Excel
```

Os nomes das empresas nos arquivos, os limites de destaque, a estrutura da DRE, os grupos do plano de contas e os parâmetros dos alertas ficam em [`config.py`](ledger_trial_control/config.py).

## Por que confiar nos números

- **Todo PDF é conferido antes do uso.** Saldo anterior + débito − crédito = saldo atual em cada conta, débitos = créditos, ativo = passivo + resultado, e soma dos lançamentos = total impresso no PDF. Os resultados ficam na aba *Validação*.
- **Um relatório confere o outro.** A aba *Conferência* compara o balancete com o razão, conta por conta.
- **Aritmética exata.** Os valores são lidos como `Decimal`, nunca como ponto flutuante.
- **Nada se perde.** Processar um mês de novo substitui o mês e registra o que mudou. A planilha anterior vai para `backup/` antes de cada gravação, e um arquivo aberto no Excel nunca é sobrescrito.
- **Os testes comparam a leitura com um simulador.** Os PDFs de exemplo vêm de um simulador de partidas dobradas. Assim, cada lançamento lido é comparado com o lançamento feito.

## Leitura de PDFs difíceis

Os PDFs do sistema contábil não têm estrutura de tabela e trazem armadilhas: cópias invisíveis do texto em cinza, históricos em várias linhas, nomes cortados pela coluna e contas ausentes do balancete porque abrem e fecham o mês em zero. A leitura usa a posição, a cor e a fonte de cada texto, e as contas ausentes são completadas com o razão. Os exemplos reproduzem essas armadilhas.

## Estrutura do projeto

```
ledger_trial_control/
├── pdf_text.py              posição do texto, valores, cabeçalho e período
├── trial_balance.py         leitura e conferência do balancete
├── ledger.py                leitura e conferência do razão
├── compare.py               diferenças entre duas versões
├── income_statement.py      contas de resultado, da receita bruta ao resultado líquido
├── analysis.py              reconhecimento de fornecedor e os três alertas
├── labels.py                todos os rótulos bilíngues, em um só lugar
├── *_workbook.py            as três saídas em Excel
└── app.py                   as três funções e o monitoramento das pastas
scripts/make_samples.py      empresa fictícia: simulador e geração dos PDFs
tests/                       testes com pytest, executados pelo GitHub Actions
```

## Limites

- Lê um único layout: os relatórios *Balancete* e *Razão* de um sistema contábil brasileiro, com textos em português. Para outro sistema, adapte `trial_balance.py` e `ledger.py`; o restante só usa o resultado deles.
- PDFs escaneados (imagens) não são suportados.
- Os alertas são sugestões. Eles comparam os lançamentos entre si e não conhecem a sua política contábil.

## Licença

[MIT](LICENSE)

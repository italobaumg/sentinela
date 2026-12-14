# Sentinela

Aplicativo desktop em Python que lê folhas de ponto em PDF, separa as páginas por ano e gera uma **planilha Excel consolidada (.xlsx)** com as jornadas registradas acima de oito horas.

## Contexto do projeto

O Sentinela foi desenvolvido para apoiar centenas de execuções trabalhistas em que os trabalhadores obtiveram o direito à indenização pelo intervalo intrajornada, a pausa ininterrupta de uma hora destinada a descanso e alimentação prevista nos casos tratados.

Antes da automação, o operador precisava conferir as folhas de ponto dia a dia, identificar as jornadas acima de oito horas e organizar manualmente as ocorrências por mês. A consolidação mensal era necessária para apurar o valor devido e os reflexos da indenização em outras rubricas. Ao automatizar a identificação e a organização das jornadas, o Sentinela economizou horas de trabalho manual.

## Interface

![Tela da versão original do Sentinela, com campos para o PDF de entrada e a pasta de saída](docs/interface.png)

Na versão deste repositório, o seletor da pasta de saída é aberto ao clicar em **Executar**.

## Demonstração com três anos de folhas de ponto

| Arquivo | Conteúdo |
| --- | --- |
| [Folhas de ponto de 2017 a 2019](exemplos/folhaponto_2017_2019_anonimizada.pdf) | PDF de entrada com 36 folhas mensais. Os valores dos sete campos de identificação do cabeçalho foram removidos. |
| [Planilha consolidada (.xlsx)](exemplos/Jornadas_Acima_de_8h_Consolidado.xlsx) | Resultado gerado pelo Sentinela, com os dias nas linhas e os meses de 2017 a 2019 nas colunas. |

O processamento identificou **287 jornadas acima de oito horas** no conjunto de demonstração.

| Ano | Jornadas selecionadas |
| --- | ---: |
| 2017 | 87 |
| 2018 | 87 |
| 2019 | 113 |

Cada célula preenchida contém a duração total registrada naquele dia, em horas e minutos. A conferência do intervalo efetivamente usufruído e o cálculo das parcelas seguem os critérios aplicáveis a cada execução.

## Como executar

Com Python 3.10 ou superior e Tkinter disponível, abra o PowerShell na pasta do projeto e execute:

```powershell
py -m pip install -r requirements.txt
py sentinela.py
```

Selecione o PDF, clique em **Executar** e escolha a pasta de saída. O app gera um PDF e um arquivo Excel por ano, além da planilha `Jornadas_Acima_de_8h_Consolidado.xlsx` com todos os anos lado a lado.

O PDF de entrada precisa ter uma camada de texto com o campo `Período`, datas no formato `DD/MM` ou `DD/MM/AAAA` e o campo `Horas Trabalhadas: HH:MM`. Páginas sem período reconhecido são contabilizadas no fim da execução.

## Tecnologias

Python, Tkinter, PyMuPDF e openpyxl. O processamento acontece localmente.

# Batimento de Remessas

> **EN:** Python desktop tool that compares daily portfolio files and shows which contracts entered and left the base from one day to the next, keeping a cumulative history in Excel.

![Batimento por CPF/CNPJ entre 5 remessas de exemplo.](docs/app.png)
<sub>Batimento por CPF/CNPJ entre 5 remessas de exemplo.</sub>

![Aba Resultados do Excel gerado: quem entrou e quem saiu da base, por cooperativa e flag.](docs/resultados.png)
<sub>Aba Resultados do Excel gerado: quem entrou e quem saiu da base, por cooperativa e flag.</sub>


Ferramenta desktop em Python que compara os arquivos diários de remessa de uma carteira de cobrança e mostra **quem entrou e quem saiu da base** de um dia para o outro, mantendo um histórico acumulado em Excel.

Nasceu como conversão de duas macros VBA para Python, com interface gráfica, execução em segundo plano e um relatório completo que as macros não geravam.

<!-- Adicione aqui um print da tela: ![Tela](docs/tela.png) -->

## O que faz

- Procura os arquivos `remessa*.csv` de um período (a data vem do nome do arquivo, no formato `DD.MM.AAAA`) e compara cada dia com o dia anterior.
- Dois tipos de batimento:
  - **Por CPF/CNPJ**: identifica clientes que entraram ou saíram da carteira.
  - **Por Contrato**: identifica contratos que entraram ou saíram, mesmo quando o cliente continua na base com outro contrato.
- Gera um Excel com:
  - abas de **entradas** e **saídas** do período;
  - **histórico acumulado** que não duplica registros quando o mesmo período é processado de novo;
  - aba **Resultados** com tabelas de contagem por Cooperativa × Situação (Judicial/Extrajudicial), no lugar da tabela dinâmica da macro original;
  - relatório **completo** opcional, com todas as colunas originais da remessa para cada registro que entrou ou saiu.
- Interface com barra de progresso, log em tempo real e botão de cancelar (o processamento roda numa thread separada, sem travar a tela).

## Estrutura

```
batimento_core.py        regras de negócio (sem interface; pode ser usado em scripts)
batimento_gui.py         interface Tkinter
gerar_dados_exemplo.py   gera remessas fictícias para teste
exemplos/remessas/       5 dias de remessas fictícias prontas para testar
assets/                  logos opcionais do cabeçalho
```

## Como rodar

Requer Python 3.10 ou superior.

```bash
pip install -r requirements.txt
python batimento_gui.py
```

A pasta de exemplos já vem preenchida. Para testar, use o período **01/12/2026 a 07/12/2026**.

Para gerar outra massa de teste:

```bash
python gerar_dados_exemplo.py --dias 10 --clientes 500
```

### Uso sem interface

```python
from datetime import datetime
import batimento_core as core

resultado = core.comparar_remessas_contrato(
    pasta="exemplos/remessas",
    arquivo_saida="Batimento_Contrato.xlsx",
    data_inicial=datetime(2026, 12, 1),
    data_final=datetime(2026, 12, 7),
)
print(resultado)
```

## Configuração

Copie `.env.example` para `.env` e ajuste, se quiser mudar os valores padrão:

| Variável | Para que serve |
|---|---|
| `BATIMENTO_PASTA_REMESSAS` | pasta onde ficam as remessas |
| `BATIMENTO_PASTA_SAIDA` | pasta sugerida para o Excel de saída |
| `BATIMENTO_LOGO_ESQUERDA` / `BATIMENTO_LOGO_DIREITA` | imagens do cabeçalho (padrão: `assets/logo_esquerda.png` e `assets/logo_direita.png`) |

Sem logos, o cabeçalho mostra só o título.

## Formato esperado da remessa

CSV separado por `;`, com cabeçalho na primeira linha. Colunas usadas:

| Coluna | Usada em |
|---|---|
| uma coluna com `CPF` no nome | batimento por CPF/CNPJ |
| `ContratoFinal` | batimento por contrato |
| `ContaFinal` | batimento por contrato (informativa) |
| `Cooperativa` | resumo |
| `Flag Judicial` (`S`/`N`) | resumo (Judicial/Extrajudicial) |
| `Flag VIP` | informativa |

As demais colunas são copiadas para o relatório completo. Valores no formato texto do Excel (`="0123"`) são tratados automaticamente.

## Gerar executável (Windows)

```bash
pip install pyinstaller
pyinstaller --onefile --windowed --name BatimentoRemessas --add-data "assets;assets" batimento_gui.py
```

## Tecnologias

Python, Tkinter, openpyxl, Pillow, threading, PyInstaller.

---

Os dados da pasta `exemplos/` são fictícios, gerados por `gerar_dados_exemplo.py`.

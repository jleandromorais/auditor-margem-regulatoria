# Auditor de Margem Regulatória

Ferramenta para auditar automaticamente planilhas Excel (`.xlsx`) de **Margem
Regulatória**, verificando a consistência dos cálculos de investimento e
depreciação na aba `MARGEM` (linhas 9 a 583).

Disponível em duas formas, ambas usando a mesma lógica de auditoria:

- **CLI** (`program.py`) — roda no terminal.
- **Interface gráfica** (`auditor_app.py`) — janela Tkinter, sem precisar de terminal.

## O que é verificado

O auditor roda 7 checks sobre a aba `MARGEM`:

1. Investimento Líquido = Inv. Bruto Acumulado − Depreciação Acumulada (`J = F − I`)
2. Acumulado do Investimento Bruto correto mês a mês (`F = E + F anterior`)
3. Acumulado da Depreciação Corrigida correto mês a mês (`I = H + I anterior`)
4. Investimento Líquido nunca negativo (`J ≥ 0`)
5. Convergência final: ativo totalmente depreciado na última linha (`J583 = 0`)
6. TIR = 20% (célula `MARGEM!D5`)
7. Depreciação total = 0 (célula `MARGEM!D6`)

Além do resumo por check, é gerado um detalhamento linha a linha apontando
exatamente onde há divergência.

## Requisitos

- Python 3.10+
- [openpyxl](https://pypi.org/project/openpyxl/)

```bash
pip install openpyxl
```

## Uso — linha de comando (`program.py`)

```bash
# Audita a planilha padrão configurada no script
python program.py

# Audita uma planilha específica
python program.py "minha_planilha.xlsx"

# Também exporta um relatório CSV
python program.py "minha_planilha.xlsx" --csv

# Também grava uma aba AUDITORIA numa cópia do Excel
python program.py "minha_planilha.xlsx" --excel

# Mostra todas as linhas no detalhe (não só as com erro)
python program.py "minha_planilha.xlsx" --detalhe
```

Sem argumento e sem planilha padrão configurada, o script varre a pasta atual
em busca de arquivos `.xlsx` com a aba `MARGEM` e oferece um menu para escolher
qual auditar.

O código de saída é `0` se todos os checks passarem em todas as planilhas
auditadas, ou `1` caso haja alguma divergência — útil para rodar em scripts/CI.

## Uso — interface gráfica (`auditor_app.py`)

```bash
python auditor_app.py
```

1. Clique em **Selecionar planilha(s)** e escolha um ou mais arquivos `.xlsx`.
2. Marque se quer gerar a cópia auditada em Excel e/ou um relatório CSV.
3. Clique em **▶ Auditar**.
4. O resultado aparece colorido na tela (verde = OK, vermelho = erro).

A auditoria roda em uma thread separada para não travar a janela.

## Saída gerada

- **`NomeDaPlanilha_auditada.xlsx`** — cópia do arquivo original com uma aba
  extra `AUDITORIA` no início, contendo o resumo dos checks e o detalhe linha
  a linha, com células coloridas (verde/vermelho) indicando o status.
- **`NomeDaPlanilha_auditoria.csv`** — mesmo relatório em formato CSV.

O arquivo original nunca é modificado.

## Gerando o executável (.exe)

Use o script `build_exe.bat` para empacotar a interface gráfica com PyInstaller
e gerar um `.exe` standalone, que pode ser distribuído sem precisar instalar
Python na máquina de destino.

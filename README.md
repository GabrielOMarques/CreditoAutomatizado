# Automação de Cálculo de Limite de Crédito

Este projeto é uma automação em Python que processa uma base de clientes e calcula um **novo limite de crédito** com base em regras de negócio, como score, faturamento mensal, média de atraso e percentual de notas pagas no prazo.  

É um projeto de aprendizado em **RPA (Robotic Process Automation)** e manipulação de Excel com Python, voltado para prática de regras de negócio e automação de processos financeiros.

---

## Funcionalidades

- Lê uma planilha Excel (`base_credito.xlsx`) com os dados dos clientes.
- Calcula um **limite sugerido** para cada cliente com base em score e faturamento.
- Ajusta o limite de acordo com:
  - Média de dias em atraso.
  - Percentual de notas pagas no prazo.
  - Limites máximos e mínimos predefinidos.
- Atualiza a planilha com a coluna **Limite Sugerido**.
- Logging detalhado do processamento (informações, avisos e erros).

---

## Regras de negócio implementadas

1. **Cálculo do limite sugerido** baseado no score e faturamento mensal:  

| Score           | Fator (%) |
|-----------------|-----------|
| 0  - 299        | 5%        |
| 300 - 499       | 10%       |
| 500 - 699       | 15%       |
| 700 - 899       | 20%       |
| 900 - 1000      | 25%       |

2. **Ajustes adicionais:**
   - Média de atraso > 60 dias: redução de 20% no limite.
   - Média de atraso entre 31 e 60 dias: redução de 10%.
   - Percentual de notas pagas > 90%: aumento de 10%.
   - Percentual de notas pagas < 60%: redução de 15%.

3. **Limites máximos e mínimos:**
   - Nenhum limite deve ultrapassar **R$50.000**.
   - Score < 300: limite máximo de **R$2.000**.
   - Score > 900 e notas no prazo > 95%: limite mínimo de **R$10.000**.

---

## Requisitos

- Python 3.8 ou superior
- Bibliotecas Python:
  - `openpyxl`
  - `math`
  - `logging`

> Instale as dependências com:
```bash
pip install openpyxl

Estrutura do projeto
.
├─ base_credito.xlsx      # Planilha com os dados dos clientes
├─ calculo_credito.py     # Script principal
├─ README.md              # Este arquivo
└─ logs/                  # (Opcional) Pasta para salvar logs


O script irá adicionar automaticamente a coluna Limite Sugerido na planilha.

Como rodar

Clone o repositório:
git clone <URL_DO_REPOSITORIO>
cd <NOME_DO_REPOSITORIO>


Instale as dependências:
pip install openpyxl


Coloque sua planilha base_credito.xlsx na mesma pasta do script.
Execute o script:
python calculo_credito.py

Confira os logs no console para acompanhar o processamento.

Observações

Projeto criado para fins de aprendizado e simulação de cálculo de limite de crédito.
Não utiliza dados reais de clientes.
Ideal para treinar automação de processos, manipulação de Excel e aplicação de regras de negócio com Python.

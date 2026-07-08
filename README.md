# Gerador de Relatórios de Ordens de Serviço (OS)

Script em Python que automatiza a geração de relatórios gerenciais em Excel a partir de planilhas de controle de Ordens de Serviço (OS), com histórico de acompanhamento e cálculo automático de entradas/saídas por responsável.

> **Nota:** este projeto é uma versão anonimizada de uma automação real que desenvolvi no ambiente de trabalho. Nomes de empresas, pessoas e arquivos foram substituídos por dados fictícios para preservar a confidencialidade do cliente/empregador original. A lógica de negócio e a qualidade técnica do código são idênticas ao projeto real.

## 🎯 O que o script faz

1. **Lê** uma planilha de Ordens de Serviço e uma planilha auxiliar de "carteiras" (cadastro de clientes por responsável/gerenciadora)
2. **Cruza os dados** (merge), remove duplicatas e aplica regras de negócio para reatribuir responsáveis conforme o status/etapa de cada OS
3. **Filtra** as OS em atraso (60+ dias) e também as "aprovadas sem movimentação"
4. **Compara com o histórico** salvo em execuções anteriores (arquivos JSON), calculando quantas OS entraram/saíram da fila de cada responsável desde a última execução
5. **Gera um relatório Excel** por gerenciadora/carteira, com múltiplas abas, tabelas dinâmicas (pivot), formatação condicional (cores para entrada/saída), congelamento de painéis e larguras de coluna automáticas

## 🧠 Principais conceitos técnicos demonstrados

- Manipulação de dados tabulares com `pandas` (merge, groupby, pivot, deduplicação)
- Geração de planilhas Excel formatadas com `openpyxl` (estilos, cores, bordas, merge de células, larguras automáticas)
- Normalização de texto para resolver inconsistências de acentuação/maiúsculas entre planilhas
- Persistência de histórico entre execuções usando arquivos JSON
- Cálculo de variação (entrada/saída) comparando snapshots de diferentes datas
- Código organizado em funções pequenas e reutilizáveis, com configuração centralizada no topo do arquivo
- Tratamento de erros nos pontos de leitura de arquivo (`try/except` com mensagens claras pro usuário final)

## 📂 Estrutura esperada de arquivos

```
projeto/
├── gerador_relatorio_os.py
├── Carteiras Gerenciadoras.xlsx      ← cadastro de clientes por responsável
├── APROVADAS_SEM_MOVIMENTACAO_EXEMPLO.xlsx  ← planilha de OS aprovadas
├── <qualquer_arquivo>.xlsx            ← planilha de OS do dia (detectada automaticamente)
└── relatorios_os/                     ← pasta de saída (criada automaticamente)
    ├── OS_<gerenciadora>_<timestamp>.xlsx
    └── historico_os_<gerenciadora>.json
```

## ▶️ Como rodar

```bash
pip install -r requirements.txt
python gerador_relatorio_os.py
```

O script detecta automaticamente o arquivo de OS mais recente na pasta (ignorando os arquivos de carteira e aprovadas). Se houver mais de um candidato, ele lista as opções e pergunta qual usar.

## ⚙️ Configuração

Todos os parâmetros ajustáveis ficam centralizados no dicionário `CONFIG`, no topo do arquivo — nomes de arquivo, códigos de exceção e a ordem de exibição dos responsáveis no relatório. Não é necessário mexer no restante do código para adaptar a nomes de arquivo ou responsáveis diferentes.

## 🗒️ Possíveis evoluções futuras

- Adicionar testes automatizados para as funções de tratamento de dados
- Permitir configuração via arquivo `.env` ou linha de comando, em vez de editar o dicionário `CONFIG` direto no código
- Adicionar gráficos nativos do Excel (via `openpyxl.chart`) para visualização das tendências históricas

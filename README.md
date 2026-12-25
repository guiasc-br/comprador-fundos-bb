# BB Fundos Analytics — Comparador, Portfólio & Simulador

Aplicação web local para comparação completa de **todos os fundos de investimento do Banco do Brasil**, montagem de portfólios ponderados com exportação em PDF no padrão visual oficial do Banco do Brasil e atualização diária automática.

## Funcionalidades

1. **Listagem Integral de Todos os Fundos do Banco do Brasil (Sem Exceções)**
   - Sincroniza diretamente da API oficial do portal GFI do Banco do Brasil (`gfi-portal-web.apps.bb.com.br`), trazendo **todos os 235+ fundos** (PF, PJ e Setor Público/Governo).
   - Respeita a classificação oficial do BB: **Carteira** (`Curto Prazo`, `Longo Prazo`, `Ações`) e **Família/Classe** (`Renda Fixa`, `Referenciado DI`, `Multimercado`, `Ações`, `Cambial Dólar`, `Cambial Euro`, `Curto Prazo`, `Dívida Externa`, `Não Referenciados`).
   - Classificação em 1 clique por **12 meses, 24 meses, 36 meses**, Ano (YTD), Mês, % do CDI, Ganho Real (IPCA), Taxa de Administração e Patrimônio Líquido, além de exportação para CSV.

2. **Comparador Gráfico Moderno vs Índices de Mercado**
   - Compare simultaneamente até 10 fundos do BB contra **CDI, IPCA, Poupança, Ibovespa** (e opcionalmente **IMA-B** e **Dólar**).
   - Gráficos interativos (Apache ECharts): **Rentabilidade Acumulada**, **Rentabilidade Real (IPCA)**, **Janelas 12M/24M/36M**, **Risco × Retorno (Scatter)** e **Drawdown**.
   - Matriz quantitativa completa (CAGR, Retorno Real, % do CDI, Volatilidade, Índice de Sharpe, Sortino, Max Drawdown, Beta), Matriz de Correlação, Eficiência de Taxas e **Parecer Técnico da Análise**.

3. **Montador de Portfólio & Relatório PDF (Padrão Visual Banco do Brasil)**
   - Monte uma carteira personalizada com o valor total a investir e o percentual de alocação em cada fundo BB.
   - Calcula a rentabilidade ponderada em **12, 24 e 36 meses**, com comparativo contra **CDI, Ibovespa e IPCA**, rentabilidade **nominal, real e líquida** (considerando IR regressivo de 20% em 12M, 17,5% em 24M e 15% em 36M).
   - Exportação em **PDF** seguindo o manual corporativo de identidade visual do Banco do Brasil (Brandzone) com a logo oficial no canto superior direito.

4. **Simulador de Investimentos (Nominal, Real IPCA e Líquido com IR Regressivo)**
   - Selecione qualquer fundo do BB, informe o valor inicial (e aporte mensal opcional) e o prazo em meses ou dias corridos.
   - Calcula **Rentabilidade Bruta (Nominal)**, **Imposto de Renda pela Tabela Regressiva (22,5% → 20% → 17,5% → 15%)**, **Rentabilidade Líquida** e **Rentabilidade Real Líquida (descontando IPCA)** com **Poder de Compra Real**.

5. **Atualização Diária Automática**
   - Atualiza automaticamente ao abrir a aplicação em um novo dia e possui botão **Atualizar** em tempo real no topo.
   - Inclui `agendar-atualizacao-diaria.ps1` para cadastrar uma tarefa diária automática no Agendador de Tarefas do Windows (09:00 e 19:00).

## Como Executar (Zero Dependências — Windows Nativo)

Não exige instalação de Node.js nem Python! Basta dar duplo clique em **`iniciar.bat`** ou executar no PowerShell:

```powershell
powershell -ExecutionPolicy Bypass -File .\server.ps1 -Port 8787 -OpenBrowser
```

Acesse: **http://localhost:8787**

### Ativar atualização automática em segundo plano no Windows:
```powershell
powershell -ExecutionPolicy Bypass -File .\agendar-atualizacao-diaria.ps1
```

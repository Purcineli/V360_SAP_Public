# Changelog

## [1.0.0] — 2026-12-03

Primeira versão marcada como estável. O código existia desde abril de 2026 sem
release; esta tag congela o estado atual e serve de referência para comparação.

### O que a automação faz

- Lê os documentos fiscais pendentes no **Virtual360**, filtrados por unidade de
  negócio e vencimento, e reconcilia com a base de fornecedores em Excel.
- Para cada documento, abre o **SAP Fiori** em "Manage Line Items", localiza o
  lançamento e decide a forma de pagamento (TED, PIX, boleto) pelo banco do
  fornecedor.
- Em documentos de **CAPEX**, entra no lançamento contábil, verifica os valores
  por elemento WBS e escolhe outro canal bancário.
- Preenche vencimento, forma de pagamento, banco, campo de atribuição e
  observação, e confirma.
- Interface em **Flet** com seleção de unidades, status de sessão (V360 e SAP) e
  log colorido em tempo real, com a automação rodando em thread separada.

### Stack

Python · Playwright (automação de navegador) · Flet (interface desktop) ·
pandas/openpyxl (planilhas) · configparser

### Testes

`test_v360_static.py` cobre as funções auxiliares que não dependem de browser
(parsing de URL, regras de valor, tratamento de planilha).

### Como rodar

```bash
pip install -r requirements.txt
playwright install chromium
python main.py
```

Antes, copie os valores reais para `config.ini` (as chaves `YOUR_*` são
placeholders) e mantenha `base_empresas.xlsx`/`fornecedores.xlsx` atualizados.

### Limitações

- Depende das credenciais e das URLs do Virtual360 e do SAP do ambiente do
  usuário: não há demo pública.
- Os seletores do SAP Fiori são sensíveis a mudança de tela; o log em tempo real
  existe justamente para identificar o ponto em que a automação parou.
- Sem CI: os testes estáticos rodam manualmente.

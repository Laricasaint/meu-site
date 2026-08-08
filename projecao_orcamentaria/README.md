# Projeção Orçamentária 2027 — Modelo Técnico Automatizado

## Arquivo
`Projecao_2027_Tecnica_Automatizada.xlsx`

## Como usar
1. Abra a aba **01_Premissas**
2. Edite **somente células amarelas**
3. Consulte **02_Consolidado** e **PA** para os valores oficiais
4. Valide **07_Checks** (identidade do saldo ≈ 0)

## Principais melhorias técnicas vs versão anterior
- Inflação médica (IPCA-SS / `infl_med`) em 2028–2029 no lugar de IPCA cheio na despesa
- Toggle `usar_margem` (prudente 95% vs melhor estimativa)
- Timing de reajuste dos planos novos (`mes_reaj_novo`, default = maio)
- Saldo consolidado oficial = Receita − (Despesa − Copart + PAS), com Pleno+ e EC 16
- Fatores de maturação de risco para Cerrado/Família
- Crescimento de vidas dos novos parametrizado (`cresc_novo_28/29`, default 0 = estabiliza)
- Abas **05_Indicadores**, **06_Cenarios**, **07_Checks**
- Campo opcional de **PAS**

## Regenerar
```bash
python3 projecao_orcamentaria/gerar_planilha_tecnica.py
```

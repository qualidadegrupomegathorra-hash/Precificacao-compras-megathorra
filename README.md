# Calculadora de Precificação (Compras) — Mega Thorra

Esta é uma versão **offline** (HTML + JS) da calculadora de precificação, baseada na lógica da aba **SIMULADOR** do Excel.

## O que já está pronto
- Entradas iguais à **BASE DE PRECIFICAÇÃO**
- Modal de **Parâmetros** (globais + por departamento) com edição e salvamento no navegador
- Cadastros de **Lojas** e **ICMS Destacado** carregados de JSON
- Cálculo automático gerando a tabela **Resultado (Precificação)**
- Importação em lote via **CSV**
- Exportação do resultado em **CSV**

## Como executar
Por segurança do navegador, o carregamento dos arquivos JSON via `fetch()` precisa de um servidor local.

### Opção 1 — VS Code (recomendado)
1. Abra a pasta desta calculadora no VS Code
2. Instale/extensão: **Live Server**
3. Clique com o botão direito em `index.html` → **Open with Live Server**

### Opção 2 — Python
Na pasta do projeto:
```bash
python -m http.server 8000
```
Abra:
http://localhost:8000

## Pasta /data
- `lojas.json` → cadastro de lojas (Loja, Cidade, UF, Regime)
- `icms_base.json` → UF → Região e UF → ICMS Interno
- `parametros_globais.json` → PIS/COFINS, taxa cartão, margem CD, etc.
- `dept_parametros.json` → MVA, Markup Loja, Agregado CD por departamento

## Observação importante sobre o modelo
O motor replica o padrão do arquivo atual:
- **VendaLoja_total = Compra * (1 + MarkupLoja)** (como na fórmula do SIMULADOR)
- **VendaCD_total** também é calculado (Compra*(1+AgregadoCD)) e influencia bases/impostos

Se você quiser que a loja venda sobre o preço do CD (ex.: VendaLoja_total = VendaCD_total*(1+MarkupLoja)), eu ajusto o motor.


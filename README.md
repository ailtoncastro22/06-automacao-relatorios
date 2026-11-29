# ⚙️ Automação de Relatórios Mensais

🇧🇷 Português · [🇺🇸 English](README.en.md)

Todo mês, 5 filiais enviam planilhas de vendas em Excel. Antes, alguém passava **horas** copiando, conferindo e montando o relatório. Este script faz tudo em **segundos**: consolida, valida, gera um Excel formatado, um **PDF executivo** e envia por e-mail.

![Prévia do relatório](outputs/relatorio_previa.png)

## 🖥️ Demo interativa
**[Abrir a demo →](https://ailtoncastro22.github.io/demos/relatorio_vendas.html)**: painel do mês consolidado e uma área para soltar a sua planilha e ver as regras de validação aplicadas na hora.

Para gerar localmente: `python src/dashboard.py` cria [`outputs/dashboard.html`](outputs/dashboard.html), um HTML autocontido que abre direto no navegador.

## 🔄 Fluxo
```mermaid
flowchart LR
    A[📁 Planilhas das filiais<br/>data/entrada/*.xlsx] --> B[Consolidar]
    B --> C{Validar}
    C -- ok --> D[📊 Excel consolidado<br/>+ resumos]
    C -- ok --> E[📄 PDF executivo<br/>KPIs + gráficos]
    C -- problema --> F[⚠️ CSV de inconsistências]
    D & E --> G[✉️ E-mail opcional]
```

## ✅ Validações automáticas
- Linhas totalmente vazias são removidas
- Datas inválidas ou **fora do mês** de referência
- **Quantidade ≤ 0**
- Valor unitário ausente
- Arquivo com **colunas faltando** é ignorado e registrado no log

Cada linha descartada vai para `outputs/inconsistencias_AAAA_MM.csv` **com o motivo**, para a filial corrigir.

## 📦 Saídas
| Arquivo | Conteúdo |
|---|---|
| [`consolidado_2025_10.xlsx`](outputs/consolidado_2025_10.xlsx) | Abas: Dados, Por filial, Por produto, Ranking vendedores |
| [`relatorio_2025_10.pdf`](outputs/relatorio_2025_10.pdf) | KPIs, destaques automáticos, receita diária, por filial e por produto |
| [`inconsistencias_2025_10.csv`](outputs/inconsistencias_2025_10.csv) | 15 linhas descartadas e o motivo |

## ▶️ Como rodar
```bash
pip install -r requirements.txt
python src/gerar_planilhas_exemplo.py          # cria planilhas de exemplo
python src/relatorio.py --ano 2025 --mes 10    # gera Excel + PDF
```
Para enviar por e-mail: copie `.env.example` para `.env`, preencha (no Gmail use uma *senha de app*) e rode com `--enviar-email`.

## ⏰ Agendamento
Sem `--ano`/`--mes`, o script processa automaticamente o **mês anterior** — ideal para rodar agendado no dia 1º.

**Windows (Agendador de Tarefas)** — todo dia 1º às 8h:
```powershell
schtasks /create /tn "RelatorioVendas" /sc monthly /d 1 /st 08:00 /tr "python C:\caminho\src\relatorio.py --enviar-email"
```
**Linux/macOS (cron)**:
```
0 8 1 * * cd /caminho && python src/relatorio.py --enviar-email
```

## 🛠️ Tecnologias
Python · pandas · openpyxl · ReportLab · Matplotlib · smtplib · argparse · logging

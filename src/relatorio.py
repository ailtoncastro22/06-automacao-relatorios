"""Automação do relatório mensal de vendas.

Lê todas as planilhas de data/entrada, valida e consolida os dados, e gera:
  - outputs/consolidado_AAAA_MM.xlsx  (dados limpos + resumos, formatado)
  - outputs/relatorio_AAAA_MM.pdf     (relatório executivo com KPIs e gráficos)
  - outputs/inconsistencias_AAAA_MM.csv (linhas descartadas e o motivo)
e, opcionalmente, envia o PDF por e-mail.

Uso:
    python src/relatorio.py                      (mês anterior)
    python src/relatorio.py --ano 2025 --mes 10
    python src/relatorio.py --ano 2025 --mes 10 --enviar-email
"""
import argparse
import logging
import os
import smtplib
import ssl
from email.message import EmailMessage
from pathlib import Path

import matplotlib

matplotlib.use("Agg")
import matplotlib.pyplot as plt
import pandas as pd
from openpyxl.styles import Font, PatternFill
from reportlab.lib import colors
from reportlab.lib.pagesizes import A4
from reportlab.lib.styles import ParagraphStyle, getSampleStyleSheet
from reportlab.lib.units import cm
from reportlab.platypus import Image, Paragraph, SimpleDocTemplate, Spacer, Table, TableStyle

BASE = Path(__file__).resolve().parents[1]
ENTRADA, SAIDA = BASE / "data" / "entrada", BASE / "outputs"
COLUNAS = ["Data", "Vendedor", "Produto", "Quantidade", "Valor Unitário"]
AZUL = colors.HexColor("#1E3A8A")
MESES = ["", "janeiro", "fevereiro", "março", "abril", "maio", "junho", "julho", "agosto",
         "setembro", "outubro", "novembro", "dezembro"]

log = logging.getLogger("relatorio")


def brl(v: float) -> str:
    return f"R$ {v:,.2f}".replace(",", "X").replace(".", ",").replace("X", ".")


# ---------------------------------------------------------------- 1. Extração e validação
def consolidar(ano: int, mes: int) -> tuple[pd.DataFrame, pd.DataFrame]:
    arquivos = sorted(ENTRADA.glob(f"*_{ano}_{mes:02d}.xlsx"))
    if not arquivos:
        raise FileNotFoundError(f"Nenhuma planilha de {mes:02d}/{ano} em {ENTRADA}")
    partes, problemas = [], []
    for arq in arquivos:
        filial = arq.stem.removeprefix("vendas_").rsplit("_", 2)[0].replace("_", " ").title().replace(" Dos ", " dos ")
        df = pd.read_excel(arq)
        faltando = set(COLUNAS) - set(df.columns)
        if faltando:
            log.error("%s ignorado: colunas ausentes %s", arq.name, faltando)
            continue
        df = df.dropna(how="all").assign(Filial=filial, Arquivo=arq.name)
        df["Data"] = pd.to_datetime(df["Data"], errors="coerce")

        regras = {
            "data inválida ou fora do mês": lambda d: ~((d.Data.dt.year == ano) & (d.Data.dt.month == mes)),
            "quantidade menor ou igual a zero": lambda d: ~(d.Quantidade > 0),
            "valor unitário ausente": lambda d: d["Valor Unitário"].isna(),
        }
        for motivo, regra in regras.items():
            mascara = regra(df)
            ruins = df[mascara].assign(Motivo=motivo)
            problemas.append(ruins)
            df = df[~mascara]
        log.info("%-45s %4d linhas válidas", arq.name, len(df))
        partes.append(df)

    dados = pd.concat(partes, ignore_index=True)
    dados["Receita"] = dados.Quantidade * dados["Valor Unitário"]
    return dados, pd.concat(problemas, ignore_index=True)


# ---------------------------------------------------------------- 2. Excel consolidado
def salvar_excel(dados: pd.DataFrame, destino: Path) -> dict[str, pd.DataFrame]:
    resumos = {
        "Por filial": dados.groupby("Filial").agg(Vendas=("Receita", "size"), Receita=("Receita", "sum")).sort_values("Receita", ascending=False),
        "Por produto": dados.groupby("Produto").agg(Quantidade=("Quantidade", "sum"), Receita=("Receita", "sum")).sort_values("Receita", ascending=False),
        "Ranking vendedores": dados.groupby(["Filial", "Vendedor"]).Receita.sum().sort_values(ascending=False).head(10).to_frame(),
    }
    with pd.ExcelWriter(destino, engine="openpyxl") as xw:
        dados.drop(columns="Arquivo").to_excel(xw, sheet_name="Dados", index=False)
        for nome, df in resumos.items():
            df.to_excel(xw, sheet_name=nome)
        for ws in xw.book.worksheets:
            ws.freeze_panes = "A2"
            for col in ws.columns:
                largura = max(len(str(c.value or "")) for c in col) + 2
                ws.column_dimensions[col[0].column_letter].width = min(largura, 30)
                for c in col[1:]:
                    if isinstance(c.value, float):
                        c.number_format = '"R$" #,##0.00'
            for c in ws[1]:
                c.font = Font(bold=True, color="FFFFFF")
                c.fill = PatternFill("solid", fgColor="1E3A8A")
    return resumos


# ---------------------------------------------------------------- 3. Gráficos e PDF
def graficos(dados: pd.DataFrame, pasta: Path) -> list[Path]:
    caminhos = []
    fig, ax = plt.subplots(figsize=(7, 3.2))
    diario = dados.groupby(dados.Data.dt.day).Receita.sum()
    ax.fill_between(diario.index, diario.values / 1e3, color="#93C5FD")
    ax.plot(diario.index, diario.values / 1e3, color="#1E3A8A", lw=2)
    ax.set(title="Receita diária (R$ mil)", xlabel="Dia do mês")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout(); caminhos.append(pasta / "_diario.png"); fig.savefig(caminhos[-1], dpi=160); plt.close(fig)

    fig, ax = plt.subplots(figsize=(7, 3.2))
    filial = dados.groupby("Filial").Receita.sum().sort_values()
    ax.barh(filial.index, filial.values / 1e3, color="#2563EB")
    for y, v in enumerate(filial.values):
        ax.text(v / 1e3, y, f" {v/1e3:,.1f}".replace(".", ","), va="center", fontsize=8)
    ax.set_title("Receita por filial (R$ mil)")
    ax.spines[["top", "right"]].set_visible(False)
    fig.tight_layout(); caminhos.append(pasta / "_filial.png"); fig.savefig(caminhos[-1], dpi=160); plt.close(fig)
    return caminhos


def gerar_pdf(dados, problemas, resumos, ano, mes, destino: Path) -> None:
    est = getSampleStyleSheet()
    titulo = ParagraphStyle("t", parent=est["Title"], textColor=AZUL, alignment=0)
    h2 = ParagraphStyle("h2", parent=est["Heading2"], textColor=AZUL)
    doc = SimpleDocTemplate(str(destino), pagesize=A4, leftMargin=2 * cm, rightMargin=2 * cm, topMargin=1.5 * cm)

    kpis = [["Receita total", "Vendas", "Ticket médio", "Filiais"],
            [brl(dados.Receita.sum()), f"{len(dados):,}".replace(",", "."), brl(dados.Receita.mean()), str(dados.Filial.nunique())]]
    t_kpi = Table(kpis, colWidths=[4.2 * cm] * 4)
    t_kpi.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), AZUL), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("BACKGROUND", (0, 1), (-1, 1), colors.HexColor("#DBEAFE")), ("FONTSIZE", (0, 1), (-1, 1), 13),
        ("FONTNAME", (0, 1), (-1, 1), "Helvetica-Bold"), ("ALIGN", (0, 0), (-1, -1), "CENTER"),
        ("TOPPADDING", (0, 1), (-1, 1), 8), ("BOTTOMPADDING", (0, 1), (-1, 1), 8)]))

    prod = resumos["Por produto"].reset_index()
    linhas = [["Produto", "Quantidade", "Receita", "% do total"]]
    total = prod.Receita.sum()
    linhas += [[r.Produto, f"{r.Quantidade:,}".replace(",", "."), brl(r.Receita), f"{r.Receita/total:.1%}".replace(".", ",")] for r in prod.itertuples()]
    t_prod = Table(linhas, colWidths=[5.5 * cm, 3 * cm, 4.5 * cm, 3 * cm])
    t_prod.setStyle(TableStyle([
        ("BACKGROUND", (0, 0), (-1, 0), AZUL), ("TEXTCOLOR", (0, 0), (-1, 0), colors.white),
        ("ROWBACKGROUNDS", (0, 1), (-1, -1), [colors.white, colors.HexColor("#F3F4F6")]),
        ("ALIGN", (1, 0), (-1, -1), "RIGHT"), ("GRID", (0, 0), (-1, -1), 0.25, colors.HexColor("#CBD5E1"))]))

    imgs = graficos(dados, SAIDA)
    top = resumos["Ranking vendedores"].reset_index().iloc[0]
    melhor_filial = resumos["Por filial"].index[0]
    elementos = [
        Paragraph(f"Relatório de Vendas — {MESES[mes].capitalize()}/{ano}", titulo),
        Paragraph(f"Gerado automaticamente a partir de {dados.Arquivo.nunique()} planilhas de filiais.", est["Italic"]),
        Spacer(1, 12), t_kpi, Spacer(1, 14),
        Paragraph("Destaques", h2),
        Paragraph(f"• Filial com maior receita: <b>{melhor_filial}</b> ({brl(resumos['Por filial'].Receita.iloc[0])}).", est["Normal"]),
        Paragraph(f"• Melhor vendedor(a): <b>{top.Vendedor}</b> ({top.Filial}) com {brl(top.Receita)}.", est["Normal"]),
        Paragraph(f"• <b>{len(problemas)}</b> linhas com inconsistências foram descartadas (ver anexo CSV).", est["Normal"]),
        Spacer(1, 8), Image(str(imgs[0]), width=16 * cm, height=7.3 * cm),
        Image(str(imgs[1]), width=16 * cm, height=7.3 * cm),
        Paragraph("Receita por produto", h2), t_prod,
    ]
    doc.build(elementos)
    for i in imgs:
        i.unlink()


# ---------------------------------------------------------------- 4. E-mail (opcional)
def enviar_email(anexos: list[Path], ano: int, mes: int) -> None:
    """Credenciais via variáveis de ambiente (arquivo .env): SMTP_HOST, SMTP_PORT, SMTP_USER, SMTP_PASS, EMAIL_PARA."""
    from dotenv import load_dotenv
    load_dotenv(BASE / ".env")
    obrig = ["SMTP_HOST", "SMTP_USER", "SMTP_PASS", "EMAIL_PARA"]
    if any(not os.getenv(v) for v in obrig):
        log.warning("E-mail não enviado: configure %s no arquivo .env", ", ".join(obrig))
        return
    msg = EmailMessage()
    msg["Subject"] = f"Relatório de vendas {mes:02d}/{ano}"
    msg["From"], msg["To"] = os.environ["SMTP_USER"], os.environ["EMAIL_PARA"]
    msg.set_content(f"Olá,\n\nSegue o relatório de vendas de {MESES[mes]}/{ano}, gerado automaticamente.\n")
    for a in anexos:
        msg.add_attachment(a.read_bytes(), maintype="application", subtype="octet-stream", filename=a.name)
    with smtplib.SMTP(os.environ["SMTP_HOST"], int(os.getenv("SMTP_PORT", 587)), timeout=30) as s:
        # Sem context=, o smtplib NÃO valida o certificado do servidor (CERT_NONE): a senha ficaria
        # exposta a quem estiver na mesma rede. create_default_context() valida cadeia e hostname.
        s.starttls(context=ssl.create_default_context())
        s.login(os.environ["SMTP_USER"], os.environ["SMTP_PASS"])
        s.send_message(msg)
    log.info("E-mail enviado para %s", os.environ["EMAIL_PARA"])


def main() -> None:
    anterior = pd.Timestamp.today().to_period("M") - 1  # padrão: mês passado (ideal para agendamento)
    p = argparse.ArgumentParser(description="Gera o relatório mensal de vendas")
    p.add_argument("--ano", type=int, default=anterior.year)
    p.add_argument("--mes", type=int, default=anterior.month)
    p.add_argument("--enviar-email", action="store_true")
    args = p.parse_args()
    logging.basicConfig(level=logging.INFO, format="%(asctime)s %(levelname)-7s %(message)s", datefmt="%H:%M:%S")

    SAIDA.mkdir(exist_ok=True)
    sufixo = f"{args.ano}_{args.mes:02d}"
    try:
        dados, problemas = consolidar(args.ano, args.mes)
    except FileNotFoundError as e:
        log.error(e)
        raise SystemExit(1)
    resumos = salvar_excel(dados, SAIDA / f"consolidado_{sufixo}.xlsx")
    problemas.drop(columns=["Arquivo"]).to_csv(SAIDA / f"inconsistencias_{sufixo}.csv", index=False, encoding="utf-8-sig")
    gerar_pdf(dados, problemas, resumos, args.ano, args.mes, SAIDA / f"relatorio_{sufixo}.pdf")
    log.info("Receita total: %s | %d vendas | %d inconsistências", brl(dados.Receita.sum()), len(dados), len(problemas))
    if args.enviar_email:
        enviar_email([SAIDA / f"relatorio_{sufixo}.pdf", SAIDA / f"consolidado_{sufixo}.xlsx"], args.ano, args.mes)


if __name__ == "__main__":
    main()

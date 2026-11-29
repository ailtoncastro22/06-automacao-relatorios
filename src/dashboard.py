"""Gera o painel web do relatório mensal (outputs/dashboard.html).

Duas partes:
  1. Painel do mês consolidado (mesmos dados do Excel e do PDF), com filtro por filial
  2. "Teste com a sua planilha": o visitante solta um .xlsx/.csv e o navegador aplica as mesmas
     regras de validação do script Python, sem enviar o arquivo para lugar nenhum

Uso:  python src/dashboard.py [--ano 2025 --mes 10]
"""
import argparse
import logging
from pathlib import Path

import pandas as pd

import relatorio
from painel import gerar

RAIZ = Path(__file__).resolve().parents[1]


def main():
    ap = argparse.ArgumentParser()
    ap.add_argument("--ano", type=int, default=2025)
    ap.add_argument("--mes", type=int, default=10)
    a = ap.parse_args()
    logging.basicConfig(level=logging.WARNING)

    dados_ok, problemas = relatorio.consolidar(a.ano, a.mes)
    dados_ok["Data"] = dados_ok.Data.dt.strftime("%Y-%m-%d")
    problemas["Data"] = pd.to_datetime(problemas.Data, errors="coerce").dt.strftime("%Y-%m-%d").fillna("inválida")
    cols = ["Data", "Filial", "Vendedor", "Produto", "Quantidade", "Valor Unitário"]
    exemplo = pd.read_excel(sorted(relatorio.ENTRADA.glob(f"*_{a.ano}_{a.mes:02d}.xlsx"))[0])
    exemplo["Data"] = pd.to_datetime(exemplo.Data, errors="coerce").dt.strftime("%Y-%m-%d").fillna("")
    dados = {
        "mes": f"{a.ano}-{a.mes:02d}", "nome_mes": f"{relatorio.MESES[a.mes]} de {a.ano}",
        "vendas": dados_ok[cols].values.tolist(),
        "problemas": problemas[cols + ["Motivo"]].fillna("").values.tolist(),
        "exemplo": exemplo[relatorio.COLUNAS].fillna("").values.tolist(),
        "colunas": relatorio.COLUNAS,
    }

    css = """
.soltar{border:2px dashed var(--line);border-radius:12px;padding:22px;text-align:center;color:var(--text2);transition:.15s}
.soltar.ativo{border-color:var(--accent);background:var(--hover)}
.soltar b{color:var(--text)}
"""
    corpo = """
<div class="filtros"><label>Filial<select id="f-filial"></select></label>
  <span class="dica" id="info"></span></div>
<section class="kpis" id="kpis"></section>
<div class="grade">
  <div class="cartao"><h2>Receita por filial</h2><p class="nota">Clique numa barra para filtrar</p><div class="area-grafico"><canvas id="g-filial"></canvas></div></div>
  <div class="cartao"><h2>Receita por produto</h2><div class="area-grafico"><canvas id="g-produto"></canvas></div></div>
  <div class="cartao largo"><h2>Receita por dia</h2><div class="area-grafico"><canvas id="g-dia"></canvas></div></div>
  <div class="cartao"><h2>Ranking de vendedores</h2><div class="tabela-wrap" id="t-vend"></div></div>
  <div class="cartao"><h2>Linhas descartadas na validação</h2><p class="nota">O script separa e explica, em vez de corromper o relatório.</p><div class="tabela-wrap" id="t-prob"></div></div>
</div>

<h2 style="margin:28px 0 4px">Teste com a sua planilha</h2>
<p class="dica" style="margin:0 0 10px">Use um .xlsx ou .csv com as colunas <b>Data, Vendedor, Produto, Quantidade, Valor Unitário</b>.
O arquivo é lido só no seu navegador e não é enviado a lugar nenhum.</p>
<div class="grade">
  <div class="cartao largo">
    <div class="soltar" id="soltar"><b>Arraste a planilha aqui</b> ou <label style="color:var(--accent);cursor:pointer;text-decoration:underline">escolha um arquivo<input type="file" id="arquivo" accept=".xlsx,.xls,.csv" hidden></label>
      <div style="margin-top:10px;display:flex;gap:8px;justify-content:center;flex-wrap:wrap">
        <button class="botao" id="exemplo">Usar planilha de exemplo (com erros)</button>
        <button class="botao" id="modelo">Baixar modelo em CSV</button>
      </div></div>
    <div class="filtros" style="position:static;margin:12px 0 0"><label>Mês de referência<input type="text" id="mes-ref" placeholder="AAAA-MM" style="min-width:110px"></label>
      <span class="dica" id="arq-info"></span></div>
    <section class="kpis" id="kpis-teste" style="margin:12px 0 0"></section>
    <div class="tabela-wrap" id="t-teste" style="margin-top:10px"></div>
  </div>
</div>"""

    script = r"""
const [DT, FIL, VEND, PROD, QTD, VU, MOT] = [0, 1, 2, 3, 4, 5, 6];
const filiais = [...new Set(D.vendas.map((v) => v[FIL]))].sort();
opcoes("#f-filial", filiais, "Todas");
$("#info").textContent = `Referência: ${D.nome_mes} · ${filiais.length} planilhas consolidadas`;

function atualizar() {
  const f = $("#f-filial").value, s = SERIES();
  const vs = D.vendas.filter((v) => !f || v[FIL] === f), ps = D.problemas.filter((p) => !f || p[FIL] === f);
  const rec = soma(vs, (v) => v[QTD] * v[VU]);
  kpis("#kpis", [
    { rotulo: "Receita", valor: brl(rec) }, { rotulo: "Vendas (linhas válidas)", valor: nf(vs.length) },
    { rotulo: "Ticket médio", valor: brl(rec / vs.length, 2) }, { rotulo: "Unidades", valor: nf(soma(vs, (v) => v[QTD])) },
    { rotulo: "Linhas descartadas", valor: nf(ps.length), nota: pct(100 * ps.length / (ps.length + vs.length)) + " do total" },
  ]);
  const pf = agrupar(D.vendas, (v) => v[FIL], (v) => v[QTD] * v[VU]); const of = [...pf.entries()].sort((a, b) => b[1] - a[1]);
  grafico("g-filial", { type: "bar", data: { labels: of.map((e) => e[0]), datasets: [{ data: of.map((e) => e[1]), backgroundColor: of.map((e) => (!f || f === e[0] ? s[0] : cor("--grid"))) }] },
    options: { indexAxis: "y", plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => brl(c.raw) } } }, scales: { x: eixoBRL, y: { grid: { display: false } } },
      onClick: (_, el) => { if (!el.length) return; const v = of[el[0].index][0]; $("#f-filial").value = f === v ? "" : v; atualizar(); } } });
  const pp = [...agrupar(vs, (v) => v[PROD], (v) => v[QTD] * v[VU]).entries()].sort((a, b) => b[1] - a[1]);
  grafico("g-produto", { type: "bar", data: { labels: pp.map((e) => e[0]), datasets: [{ data: pp.map((e) => e[1]), backgroundColor: s[2] }] },
    options: { indexAxis: "y", plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => brl(c.raw) } } }, scales: { x: eixoBRL, y: { grid: { display: false } } } } });
  const dias = [...new Set(D.vendas.map((v) => v[DT]))].sort();
  const pd_ = agrupar(vs, (v) => v[DT], (v) => v[QTD] * v[VU]);
  grafico("g-dia", { type: "bar", data: { labels: dias.map((d) => d.slice(8) + "/" + d.slice(5, 7)), datasets: [{ data: dias.map((d) => pd_.get(d) || 0), backgroundColor: s[0] }] },
    options: { plugins: { legend: { display: false }, tooltip: { callbacks: { label: (c) => brl(c.raw) } } }, scales: { y: eixoBRL, x: { grid: { display: false } } } } });
  const vend = [...new Set(vs.map((v) => v[VEND] + "|" + v[FIL]))].map((k) => { const [n, fl] = k.split("|"); const g = vs.filter((v) => v[VEND] === n && v[FIL] === fl);
    return { vendedor: n, filial: fl, vendas: g.length, receita: soma(g, (v) => v[QTD] * v[VU]) }; });
  tabela("#t-vend", [{ chave: "vendedor", rotulo: "Vendedor" }, { chave: "filial", rotulo: "Filial" }, { chave: "vendas", rotulo: "Vendas", num: true },
    { chave: "receita", rotulo: "Receita", num: true, fmt: (v) => brl(v) }], vend, { ordem: "receita" });
  tabela("#t-prob", [{ chave: "Data", rotulo: "Data" }, { chave: "Filial", rotulo: "Filial" }, { chave: "Produto", rotulo: "Produto" },
    { chave: "Quantidade", rotulo: "Qtd.", num: true }, { chave: "Motivo", rotulo: "Motivo", html: (l) => selo(l.Motivo, "--crit") }],
    ps.map((p) => ({ Data: p[DT], Filial: p[FIL], Produto: p[PROD], Quantidade: p[QTD], Motivo: p[MOT] })));
}
$("#f-filial").addEventListener("change", atualizar);
atualizar();

// ---------- validação no navegador (mesmas regras de src/relatorio.py)
let linhasTeste = null, nomeArq = "";
function paraData(v) {
  if (v instanceof Date) return isNaN(v) ? null : v;
  if (typeof v === "number") return new Date(Math.round((v - 25569) * 864e5));  // número de série do Excel
  const s = String(v ?? "").trim(); let m;
  if ((m = s.match(/^(\d{4})-(\d{2})-(\d{2})/))) return new Date(+m[1], +m[2] - 1, +m[3]);
  if ((m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})/))) return new Date(+m[3], +m[2] - 1, +m[1]);
  return null;
}
const paraNum = (v) => (typeof v === "number" ? v : v == null || String(v).trim() === "" ? NaN : Number(String(v).replace(/R\$\s?/, "").replace(/\./g, "").replace(",", ".")));
function validar() {
  if (!linhasTeste) return;
  const ref = $("#mes-ref").value.trim();
  const faltando = D.colunas.filter((c) => !(c in (linhasTeste[0] || {})));
  if (faltando.length) { $("#kpis-teste").innerHTML = ""; $("#t-teste").innerHTML = `<p class="erro" style="padding:10px;color:var(--crit)">Planilha ignorada: colunas ausentes ${esc(faltando.join(", "))}</p>`; return; }
  const regras = [
    ["data inválida ou fora do mês", (l) => { const d = paraData(l.Data); return !d || `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}` !== ref; }],
    ["quantidade menor ou igual a zero", (l) => !(paraNum(l.Quantidade) > 0)],
    ["valor unitário ausente", (l) => isNaN(paraNum(l["Valor Unitário"]))],
  ];
  const res = linhasTeste.filter((l) => D.colunas.some((c) => String(l[c] ?? "").trim() !== "")).map((l, i) => {
    const r = regras.find(([, f]) => f(l)); const d = paraData(l.Data);
    return { linha: i + 2, data: d ? d.toLocaleDateString("pt-BR") : String(l.Data ?? ""), vendedor: l.Vendedor, produto: l.Produto,
      qtd: paraNum(l.Quantidade), vu: paraNum(l["Valor Unitário"]), motivo: r ? r[0] : "" }; });
  const ok = res.filter((r) => !r.motivo), rec = soma(ok, (r) => r.qtd * r.vu);
  kpis("#kpis-teste", [{ rotulo: "Linhas lidas", valor: nf(res.length) }, { rotulo: "Válidas", valor: nf(ok.length) },
    { rotulo: "Descartadas", valor: nf(res.length - ok.length) }, { rotulo: "Receita válida", valor: brl(rec, 2) }]);
  $("#t-teste")._estado = { ordem: "motivo", desc: true };
  tabela("#t-teste", [{ chave: "linha", rotulo: "Linha", num: true }, { chave: "data", rotulo: "Data" }, { chave: "vendedor", rotulo: "Vendedor" },
    { chave: "produto", rotulo: "Produto" }, { chave: "qtd", rotulo: "Qtd.", num: true, fmt: (v) => nf(v) }, { chave: "vu", rotulo: "Valor unit.", num: true, fmt: (v) => (isNaN(v) ? "–" : brl(v, 2)) },
    { chave: "motivo", rotulo: "Validação", html: (l) => (l.motivo ? selo(l.motivo, "--crit") : selo("OK", "--good")) }], res);
}
function carregar(linhas, nome) {
  linhasTeste = linhas; nomeArq = nome;
  const meses = linhas.map((l) => paraData(l.Data)).filter(Boolean).map((d) => `${d.getFullYear()}-${String(d.getMonth() + 1).padStart(2, "0")}`);
  const cont = agrupar(meses, (m) => m, () => 1);
  $("#mes-ref").value = [...cont.entries()].sort((a, b) => b[1] - a[1])[0]?.[0] || D.mes;
  $("#arq-info").textContent = `${nome}: ${nf(linhas.length)} linhas. O mês de referência foi detectado automaticamente.`;
  validar();
}
async function lerArquivo(arq) {
  try {
    const wb = XLSX.read(await arq.arrayBuffer(), { type: "array", cellDates: true });
    carregar(XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]], { defval: "" }), arq.name);
  } catch (e) { $("#arq-info").textContent = "Não consegui ler o arquivo: " + e.message; }
}
$("#arquivo").addEventListener("change", (e) => e.target.files[0] && lerArquivo(e.target.files[0]));
const zona = $("#soltar");
["dragenter", "dragover"].forEach((ev) => zona.addEventListener(ev, (e) => { e.preventDefault(); zona.classList.add("ativo"); }));
["dragleave", "drop"].forEach((ev) => zona.addEventListener(ev, (e) => { e.preventDefault(); zona.classList.remove("ativo"); }));
zona.addEventListener("drop", (e) => e.dataTransfer.files[0] && lerArquivo(e.dataTransfer.files[0]));
$("#exemplo").addEventListener("click", () => carregar(D.exemplo.map((l) => Object.fromEntries(D.colunas.map((c, i) => [c, l[i]]))), "vendas_exemplo.xlsx"));
$("#modelo").addEventListener("click", () => baixar("modelo_vendas.csv", "﻿" + D.colunas.join(",") + "\n2025-10-01,Ana,Plano Básico,2,89.90\n", "text/csv"));
$("#mes-ref").addEventListener("input", validar);
if (location.hash === "#exemplo") $("#exemplo").click();
"""
    destino = gerar(RAIZ / "outputs" / "dashboard.html", f"Relatório de Vendas · {dados['nome_mes'].capitalize()}",
                    "Painel gerado pela mesma automação que monta o Excel e o PDF. Mais abaixo, teste as regras de validação "
                    "com a sua própria planilha.", dados, corpo, script, libs=("chart", "xlsx"),
                    repo="06-automacao-relatorios", css_extra=css)
    print(f"Painel salvo em {destino} ({destino.stat().st_size / 1024:.0f} KB)")


if __name__ == "__main__":
    main()

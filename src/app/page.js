"use client";

import { useMemo, useState } from "react";

const FIELD_MAP = {
  idPedido: ["id_pedido", "pedido", "id pedido", "numero pedido"],
  dataCompra: ["data_compra", "data compra", "data"],
  fornecedor: ["fornecedor", "supplier"],
  comprador: ["comprador", "buyer"],
  idProduto: ["id_produto", "id produto", "sku", "codigo produto"],
  produto: ["produto", "descricao", "item"],
  setor: ["setor", "categoria", "departamento", "secao"],
  curvaAbc: ["curva abc", "abc", "curva_abc"],
  qtdComprada: ["qtd_comprada", "quantidade comprada", "comprado", "qtd", "quantidade"],
  estoque: ["estoque", "estoque atual", "saldo"],
  mediaVenda: ["media_venda", "media diaria", "venda media", "media de venda"],
  coberturaCompra: ["cobertura_compra", "cobertura antes", "cobertura pré", "cobertura pre"],
  coberturaFinal: ["cobertura_final", "cobertura apos", "cobertura após"],
  excessoComprado: ["excesso_comprado", "excesso", "qtd excesso", "compra acima"],
  classificacao: ["classificacao", "classificação", "status compra"],
  motivo: ["motivo", "observacao", "observação", "justificativa"],
  ddv: ["ddv", "prazo fornecedor", "prazo", "lead time"],
};

const CRITICAL_TAGS = [
  "acima da necessidade",
  "muito acima",
  "sem venda",
  "nao informado",
  "não informado",
  "excesso",
];

const brNum = new Intl.NumberFormat("pt-BR", { maximumFractionDigits: 2 });
const brPct = new Intl.NumberFormat("pt-BR", { style: "percent", maximumFractionDigits: 1 });
const brMoney = new Intl.NumberFormat("pt-BR", { style: "currency", currency: "BRL" });

const normalize = (value) =>
  String(value ?? "")
    .toLowerCase()
    .normalize("NFD")
    .replace(/[\u0300-\u036f]/g, "")
    .replace(/[^a-z0-9]/g, "");

const parseNumber = (value) => {
  if (value == null || value === "") return 0;
  const asString = String(value).trim();
  if (!asString) return 0;
  const normalized = asString
    .replace(/\./g, "")
    .replace(",", ".")
    .replace(/[^0-9.-]/g, "");
  const parsed = Number(normalized);
  return Number.isFinite(parsed) ? parsed : 0;
};

const parseDate = (value) => {
  if (!value) return null;
  const raw = String(value).trim();
  const direct = new Date(raw);
  if (!Number.isNaN(direct.getTime())) return direct;
  const [d, m, y] = raw.split(/[\/\-.]/).map(Number);
  if (!d || !m || !y) return null;
  const iso = new Date(y < 100 ? 2000 + y : y, m - 1, d);
  return Number.isNaN(iso.getTime()) ? null : iso;
};

const loadScript = (src) =>
  new Promise((resolve, reject) => {
    const existing = document.querySelector(`script[src="${src}"]`);
    if (existing) {
      existing.addEventListener("load", resolve);
      resolve();
      return;
    }
    const script = document.createElement("script");
    script.src = src;
    script.async = true;
    script.onload = resolve;
    script.onerror = reject;
    document.body.appendChild(script);
  });

function inferColumns(headers) {
  const normalizedHeaders = headers.map((header) => ({
    raw: header,
    normalized: normalize(header),
  }));
  const map = {};
  Object.entries(FIELD_MAP).forEach(([key, candidates]) => {
    const match = normalizedHeaders.find(({ normalized }) =>
      candidates.some((candidate) => normalized.includes(normalize(candidate))),
    );
    if (match) map[key] = match.raw;
  });
  return map;
}

function inferClassification(row) {
  const text = String(row.classificacao ?? row.motivo ?? "").toLowerCase();
  if (text.includes("sem venda")) return "Compra sem venda";
  if (text.includes("muito acima")) return "Comprou muito acima da necessidade";
  if (text.includes("acima")) return "Comprou acima da necessidade";
  if (text.includes("pouco")) return "Comprou um pouco a mais";
  if (text.includes("ddv") && text.includes("inform")) return "DDV não informado";
  if (text.includes("ok") || text.includes("correta")) return "Compra OK";
  if (row.excessoComprado > 0) return "Comprou acima da necessidade";
  return "Compra OK";
}

export default function Home() {
  const [rows, setRows] = useState([]);
  const [filters, setFilters] = useState({ data: "", fornecedor: "", comprador: "", setor: "" });
  const [search, setSearch] = useState("");
  const [error, setError] = useState("");

  const handleFile = async (event) => {
    const file = event.target.files?.[0];
    if (!file) return;
    setError("");
    try {
      const ext = file.name.split(".").pop()?.toLowerCase();
      let records = [];
      if (ext === "csv") {
        const text = await file.text();
        const lines = text.split(/\r?\n/).filter(Boolean);
        const delimiter = (lines[0].match(/;/g) || []).length > (lines[0].match(/,/g) || []).length ? ";" : ",";
        const headers = lines[0].split(delimiter).map((h) => h.trim().replace(/^"|"$/g, ""));
        records = lines.slice(1).map((line) => {
          const cols = line.split(delimiter).map((c) => c.trim().replace(/^"|"$/g, ""));
          return headers.reduce((acc, header, idx) => {
            acc[header] = cols[idx] ?? "";
            return acc;
          }, {});
        });
      } else if (ext === "xlsx" || ext === "xls") {
        await loadScript("https://cdn.sheetjs.com/xlsx-0.20.3/package/dist/xlsx.full.min.js");
        const buffer = await file.arrayBuffer();
        const workbook = window.XLSX.read(buffer, { type: "array" });
        const first = workbook.SheetNames[0];
        records = window.XLSX.utils.sheet_to_json(workbook.Sheets[first], { defval: "" });
      } else {
        throw new Error("Formato inválido. Use CSV ou Excel.");
      }

      if (!records.length) throw new Error("Arquivo sem dados válidos.");
      const columns = inferColumns(Object.keys(records[0]));
      const normalizedRows = records.map((record, index) => {
        const row = {
          id: index + 1,
          idPedido: record[columns.idPedido] ?? "-",
          dataCompra: parseDate(record[columns.dataCompra]),
          fornecedor: record[columns.fornecedor] || "Não informado",
          comprador: record[columns.comprador] || "Não informado",
          idProduto: record[columns.idProduto] || "-",
          produto: record[columns.produto] || "Item sem descrição",
          setor: record[columns.setor] || "Não informado",
          qtdComprada: parseNumber(record[columns.qtdComprada]),
          estoque: parseNumber(record[columns.estoque]),
          mediaVenda: parseNumber(record[columns.mediaVenda]),
          coberturaCompra: parseNumber(record[columns.coberturaCompra]),
          coberturaFinal: parseNumber(record[columns.coberturaFinal]),
          excessoComprado: parseNumber(record[columns.excessoComprado]),
          classificacao: record[columns.classificacao] || "",
          motivo: record[columns.motivo] || "",
          ddv: parseNumber(record[columns.ddv]),
        };

        const necessary = Math.max(row.mediaVenda * (row.ddv || 1) - row.estoque, 0);
        row.necessario = necessary;
        if (!row.excessoComprado) row.excessoComprado = Math.max(row.qtdComprada - necessary, 0);
        row.classificacao = inferClassification(row);
        return row;
      });

      setRows(normalizedRows);
    } catch (err) {
      setError(err.message || "Erro ao processar arquivo.");
      setRows([]);
    }
  };

  const options = useMemo(() => {
    const uniq = (key) => [...new Set(rows.map((r) => r[key]).filter(Boolean))].sort();
    return {
      fornecedor: uniq("fornecedor"),
      comprador: uniq("comprador"),
      setor: uniq("setor"),
    };
  }, [rows]);

  const filtered = useMemo(
    () =>
      rows.filter((row) => {
        const sameDate = !filters.data || (row.dataCompra && row.dataCompra.toISOString().slice(0, 10) === filters.data);
        const okFornecedor = !filters.fornecedor || row.fornecedor === filters.fornecedor;
        const okComprador = !filters.comprador || row.comprador === filters.comprador;
        const okSetor = !filters.setor || row.setor === filters.setor;
        const inSearch =
          !search ||
          `${row.produto} ${row.fornecedor} ${row.comprador} ${row.classificacao}`.toLowerCase().includes(search.toLowerCase());
        return sameDate && okFornecedor && okComprador && okSetor && inSearch;
      }),
    [rows, filters, search],
  );

  const analytics = useMemo(() => {
    const totalItens = filtered.length;
    const acima = filtered.filter((r) => normalize(r.classificacao).includes("acima") || r.excessoComprado > 0).length;
    const semVenda = filtered.filter((r) => normalize(r.classificacao).includes("semvenda") || r.mediaVenda <= 0).length;
    const excessTotal = filtered.reduce((sum, row) => sum + row.excessoComprado, 0);
    const excessRate = totalItens ? acima / totalItens : 0;

    const aggregate = (key) => {
      const map = new Map();
      filtered.forEach((row) => map.set(row[key], (map.get(row[key]) || 0) + row.excessoComprado));
      return [...map.entries()].map(([name, value]) => ({ name, value })).sort((a, b) => b.value - a.value);
    };

    const fornecedores = aggregate("fornecedor");
    const compradores = aggregate("comprador");
    const setores = aggregate("setor");

    const criticalBy = (list) => list.filter((x) => x.value > 0).length;
    const classMap = new Map();
    filtered.forEach((row) => classMap.set(row.classificacao, (classMap.get(row.classificacao) || 0) + 1));
    const classes = [...classMap.entries()].map(([name, value]) => ({ name, value }));

    const topFornecedor = fornecedores[0];
    const topComprador = compradores[0];
    const topSetor = setores[0];

    const oppRows = [...filtered]
      .filter((r) => r.excessoComprado > 0)
      .sort((a, b) => b.excessoComprado - a.excessoComprado)
      .slice(0, 25);

    const opportunity = filtered.reduce((sum, row) => sum + row.excessoComprado * Math.max(row.mediaVenda, 1), 0);

    return {
      totalItens,
      abovePercent: excessRate,
      semVenda,
      fornecedoresCriticos: criticalBy(fornecedores),
      compradoresCriticos: criticalBy(compradores),
      opportunity,
      excessTotal,
      classes,
      fornecedores,
      compradores,
      setores,
      topFornecedor,
      topComprador,
      topSetor,
      oppRows,
    };
  }, [filtered]);

  const donut = useMemo(() => {
    const total = analytics.classes.reduce((sum, c) => sum + c.value, 0) || 1;
    let acc = 0;
    const colors = ["#39d98a", "#f7b500", "#ff6b6b", "#5d7bff", "#a675ff", "#94a3b8"];
    return analytics.classes
      .map((slice, idx) => {
        const start = (acc / total) * 360;
        acc += slice.value;
        const end = (acc / total) * 360;
        return `${colors[idx % colors.length]} ${start}deg ${end}deg`;
      })
      .join(", ");
  }, [analytics.classes]);

  const exportPdf = async () => {
    try {
      await loadScript("https://cdnjs.cloudflare.com/ajax/libs/jspdf/2.5.1/jspdf.umd.min.js");
      const { jsPDF } = window.jspdf;
      const doc = new jsPDF();
      doc.setFillColor(11, 18, 32);
      doc.rect(0, 0, 210, 297, "F");
      doc.setTextColor(240, 245, 255);
      doc.setFontSize(18);
      doc.text("AUDITORIA INTELIGENTE DE COMPRAS", 14, 20);
      doc.setFontSize(11);
      doc.text(`Itens analisados: ${analytics.totalItens}`, 14, 35);
      doc.text(`% acima da necessidade: ${brPct.format(analytics.abovePercent)}`, 14, 42);
      doc.text(`Produtos sem venda: ${analytics.semVenda}`, 14, 49);
      doc.text(`Oportunidade estimada: ${brMoney.format(analytics.opportunity)}`, 14, 56);
      doc.text("Principais insights", 14, 72);
      [
        `${brPct.format(analytics.abovePercent)} das compras estão acima da necessidade.`,
        `${analytics.topFornecedor?.name || "N/A"} concentra maior excesso comprado.`,
        `${analytics.topComprador?.name || "N/A"} precisa revisão de mix.`,
      ].forEach((line, idx) => doc.text(`• ${line}`, 14, 82 + idx * 8));
      doc.save("auditoria-compras-executiva.pdf");
    } catch {
      alert("Não foi possível exportar PDF neste ambiente.");
    }
  };

  const exportPpt = async () => {
    try {
      await loadScript("https://cdn.jsdelivr.net/npm/pptxgenjs@3.12.0/dist/pptxgen.bundle.js");
      const pptx = new window.PptxGenJS();
      pptx.layout = "LAYOUT_WIDE";
      const slide = pptx.addSlide();
      slide.background = { color: "0B1220" };
      slide.addText("AUDITORIA INTELIGENTE DE COMPRAS", { x: 0.5, y: 0.4, w: 12, h: 0.5, color: "EAF0FF", bold: true, fontSize: 24 });
      slide.addText(`Itens: ${analytics.totalItens} | Acima da necessidade: ${brPct.format(analytics.abovePercent)} | Sem venda: ${analytics.semVenda}`, {
        x: 0.5,
        y: 1.1,
        w: 12,
        h: 0.5,
        color: "A8B3CF",
        fontSize: 13,
      });
      slide.addText(`Oportunidade de redução de capital parado: ${brMoney.format(analytics.opportunity)}`, {
        x: 0.5,
        y: 1.8,
        w: 12,
        h: 0.5,
        color: "FF6B6B",
        bold: true,
        fontSize: 16,
      });
      pptx.writeFile({ fileName: "auditoria-compras-executiva.pptx" });
    } catch {
      alert("Não foi possível exportar PowerPoint neste ambiente.");
    }
  };

  const fullScreen = async () => {
    const el = document.documentElement;
    if (!document.fullscreenElement) await el.requestFullscreen();
    else await document.exitFullscreen();
  };

  const BarList = ({ title, data, limit = 10 }) => {
    const list = data.slice(0, limit);
    const max = list[0]?.value || 1;
    return (
      <section className="panel">
        <h3>{title}</h3>
        <div className="bars">
          {list.map((item) => (
            <div key={item.name} className="barRow">
              <span>{item.name}</span>
              <div className="barTrack">
                <div className="barFill" style={{ width: `${(item.value / max) * 100}%` }} />
              </div>
              <strong>{brNum.format(item.value)}</strong>
            </div>
          ))}
        </div>
      </section>
    );
  };

  return (
    <div className="dashboard">
      <header className="hero">
        <div>
          <p className="eyebrow">AUDITORIA INTELIGENTE DE COMPRAS</p>
          <h1>Diagnóstico estratégico das compras, excessos e oportunidades financeiras.</h1>
        </div>
        <div className="actions">
          <label className="upload">
            Upload CSV/Excel
            <input type="file" accept=".csv,.xlsx,.xls" onChange={handleFile} />
          </label>
          <button onClick={exportPdf}>Exportar PDF</button>
          <button onClick={exportPpt}>Exportar PowerPoint</button>
          <button onClick={fullScreen}>Tela Cheia</button>
        </div>
      </header>

      {error && <p className="error">{error}</p>}

      <section className="filters panel">
        <input type="date" value={filters.data} onChange={(e) => setFilters((f) => ({ ...f, data: e.target.value }))} />
        <select value={filters.fornecedor} onChange={(e) => setFilters((f) => ({ ...f, fornecedor: e.target.value }))}>
          <option value="">Fornecedor (todos)</option>
          {options.fornecedor.map((v) => (
            <option key={v}>{v}</option>
          ))}
        </select>
        <select value={filters.comprador} onChange={(e) => setFilters((f) => ({ ...f, comprador: e.target.value }))}>
          <option value="">Comprador (todos)</option>
          {options.comprador.map((v) => (
            <option key={v}>{v}</option>
          ))}
        </select>
        <select value={filters.setor} onChange={(e) => setFilters((f) => ({ ...f, setor: e.target.value }))}>
          <option value="">Setor (todos)</option>
          {options.setor.map((v) => (
            <option key={v}>{v}</option>
          ))}
        </select>
      </section>

      <section className="kpis">
        {[
          ["Total de itens comprados", brNum.format(analytics.totalItens), false],
          ["% compras acima da necessidade", brPct.format(analytics.abovePercent), analytics.abovePercent > 0.25],
          ["Total de produtos sem venda", brNum.format(analytics.semVenda), analytics.semVenda > 0],
          ["Fornecedores críticos", brNum.format(analytics.fornecedoresCriticos), analytics.fornecedoresCriticos > 0],
          ["Compradores críticos", brNum.format(analytics.compradoresCriticos), analytics.compradoresCriticos > 0],
          ["Oportunidade estimada", brMoney.format(analytics.opportunity), analytics.opportunity > 0],
        ].map(([label, value, danger]) => (
          <article className={`kpi ${danger ? "danger" : ""}`} key={label}>
            <p>{label}</p>
            <h2>{value}</h2>
          </article>
        ))}
      </section>

      <section className="charts">
        <section className="panel donutPanel">
          <h3>Distribuição das classificações</h3>
          <div className="donut" style={{ background: `conic-gradient(${donut || "#334155 0 360deg"})` }} />
          <ul>
            {analytics.classes.map((c) => (
              <li key={c.name}>
                <span>{c.name}</span>
                <strong>{c.value}</strong>
              </li>
            ))}
          </ul>
        </section>
        <BarList title="Top 10 fornecedores por excesso" data={analytics.fornecedores} />
        <BarList title="Top compradores com maior excesso" data={analytics.compradores} />
        <BarList title="Setores mais críticos" data={analytics.setores} />
      </section>

      <section className="panel insights">
        <h3>Inteligência executiva</h3>
        <ul>
          <li>{brPct.format(analytics.abovePercent)} das compras estão acima da necessidade.</li>
          <li>O fornecedor {analytics.topFornecedor?.name || "N/A"} concentra maior excesso comprado.</li>
          <li>O comprador {analytics.topComprador?.name || "N/A"} necessita revisão de mix.</li>
          <li>A categoria {analytics.topSetor?.name || "N/A"} concentra maior capital parado.</li>
          <li>Existem {brNum.format(analytics.semVenda)} itens sem venda relevante.</li>
        </ul>
      </section>

      <section className="panel tablePanel">
        <div className="tableTop">
          <h3>TOP oportunidades</h3>
          <input placeholder="Buscar produto, fornecedor, comprador..." value={search} onChange={(e) => setSearch(e.target.value)} />
        </div>
        <div className="tableWrap">
          <table>
            <thead>
              <tr>
                <th>Produto</th><th>Fornecedor</th><th>Comprador</th><th>Comprado</th><th>Necessário</th><th>Excesso</th><th>Cobertura Final</th><th>Classificação</th>
              </tr>
            </thead>
            <tbody>
              {analytics.oppRows.map((row) => (
                <tr key={row.id}>
                  <td>{row.produto}</td>
                  <td>{row.fornecedor}</td>
                  <td>{row.comprador}</td>
                  <td>{brNum.format(row.qtdComprada)}</td>
                  <td>{brNum.format(row.necessario)}</td>
                  <td className="dangerText">{brNum.format(row.excessoComprado)}</td>
                  <td>{brNum.format(row.coberturaFinal)}</td>
                  <td>{row.classificacao}</td>
                </tr>
              ))}
            </tbody>
          </table>
        </div>
      </section>

      <section className="boardAlert">
        “O relatório indica oportunidade imediata de melhora de caixa, redução de estoque parado e aumento de margem.”
      </section>

      <section className="panel actionPlan">
        <h3>Plano de ação</h3>
        <ul>
          {["Revisar política de compras", "Ajustar DDV fornecedores", "Cortar itens sem giro", "Painel diário de compradores", "Meta por setor"].map((item) => (
            <li key={item}><input type="checkbox" readOnly checked /> {item}</li>
          ))}
        </ul>
      </section>

      {!rows.length && <p className="hint">Anexe um arquivo CSV ou Excel para ativar o painel executivo.</p>}
    </div>
  );
}

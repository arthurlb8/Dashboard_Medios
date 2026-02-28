import { useState, useEffect } from "react";
import * as XLSX from "xlsx";
import { BarChart, Bar, XAxis, YAxis, Tooltip, ResponsiveContainer, Cell } from "recharts";

const FONT = "'Poppins', sans-serif";
const DATA_URL = "https://raw.githubusercontent.com/arthurlb8/Monitoreo_BR/main/TablaDinamica_Publicidad_Vtd9m.xlsx";

const OFFLINE_TYPES = ["TV ABIERTA", "TV PAGADA", "RADIO", "DIARIOS", "VIA PUBLICA"];
const ONLINE_TYPES = ["DIGITAL"];

const COLORS = [
  "#2563eb", "#0891b2", "#7c3aed", "#059669", "#d97706",
  "#dc2626", "#db2777", "#65a30d", "#9333ea", "#0284c7"
];

const fmt = (v: number) =>
  v >= 1000000 ? `$${(v / 1000000).toFixed(1)}M`
  : v >= 1000 ? `$${(v / 1000).toFixed(0)}K`
  : `$${v}`;

const fmtImpressions = (v: number) =>
  v >= 1000000 ? `${(v / 1000000).toFixed(1)}M`
  : v >= 1000 ? `${(v / 1000).toFixed(0)}K`
  : `${v}`;

type Row = {
  marca: string;
  fecha: Date;
  tipo: string;
  spend: number;
  impressions: number;
};

const CustomTooltip = ({ active, payload, label }: any) => {
  if (!active || !payload?.length) return null;
  return (
    <div style={{ background: "#fff", border: "1px solid #e5e7eb", borderRadius: "8px", padding: "14px 18px", fontFamily: FONT, fontSize: "11px", boxShadow: "0 4px 16px rgba(0,0,0,0.08)" }}>
      <div style={{ color: "#9ca3af", marginBottom: "10px", fontWeight: 600 }}>{label}</div>
      {payload.map((p: any) => (
        <div key={p.dataKey} style={{ display: "flex", justifyContent: "space-between", gap: "24px", marginBottom: "4px" }}>
          <span style={{ color: p.fill, fontWeight: 500 }}>{p.dataKey}</span>
          <span style={{ color: "#111827", fontWeight: 600 }}>{fmt(p.value)}</span>
        </div>
      ))}
    </div>
  );
};

export default function AdSpendDashboard() {
  const [rows, setRows] = useState<Row[]>([]);
  const [loading, setLoading] = useState(true);
  const [error, setError] = useState("");
  const [lastUpdated, setLastUpdated] = useState("");
  const [mode, setMode] = useState<"online" | "offline">("offline");
  const [typeFilter, setTypeFilter] = useState<string | null>(null);
  const [fromDate, setFromDate] = useState("");
  const [toDate, setToDate] = useState("");

  const parseData = (arrayBuffer: ArrayBuffer) => {
    const wb = XLSX.read(new Uint8Array(arrayBuffer), { type: "array" });
    const ws = wb.Sheets[wb.SheetNames[0]];
    const json: any[] = XLSX.utils.sheet_to_json(ws, { defval: "" });

    const parsed: Row[] = json
      .filter((r) => r["Fecha"] && r["Tipo de Medio"] && r["Inversión bruta"])
      .map((r) => {
        let fecha: Date;
        if (typeof r["Fecha"] === "number") {
          const d = XLSX.SSF.parse_date_code(r["Fecha"]) as any;
          fecha = new Date(d.y, d.m - 1, d.d);
        } else {
          const parts = String(r["Fecha"]).split("-");
          fecha = parts.length === 3
            ? new Date(Number(parts[2]), Number(parts[1]) - 1, Number(parts[0]))
            : new Date(r["Fecha"]);
        }
        return {
          marca: String(r["Marca"] || "").trim().toUpperCase(),
          fecha,
          tipo: String(r["Tipo de Medio"] || "").trim().toUpperCase(),
          spend: Number(r["Inversión bruta"]) || 0,
          impressions: Number(r["Ins"]) || 0,
        };
      })
      .filter((r) => !isNaN(r.fecha.getTime()));

    const dates = parsed.map((r) => r.fecha.getTime());
    const minD = new Date(Math.min(...dates));
    const maxD = new Date(Math.max(...dates));
    setFromDate(minD.toISOString().split("T")[0]);
    setToDate(maxD.toISOString().split("T")[0]);
    setLastUpdated(new Date().toLocaleString());
    setRows(parsed);
  };

  const fetchData = async () => {
    setLoading(true);
    setError("");
    try {
      const res = await fetch(DATA_URL + "?t=" + Date.now());
      if (!res.ok) throw new Error("No se pudo cargar el archivo");
      const buffer = await res.arrayBuffer();
      parseData(buffer);
    } catch (e: any) {
      setError(e.message || "Error al cargar los datos");
    } finally {
      setLoading(false);
    }
  };

  useEffect(() => { fetchData(); }, []);

  const relevantTypes = mode === "online" ? ONLINE_TYPES : OFFLINE_TYPES;

  const filtered = rows.filter((r) => {
    const inMode = relevantTypes.includes(r.tipo);
    const inType = typeFilter ? r.tipo === typeFilter : true;
    const from = fromDate ? r.fecha >= new Date(fromDate) : true;
    const to = toDate ? r.fecha <= new Date(toDate + "T23:59:59") : true;
    return inMode && inType && from && to;
  });

  const brandTotals: Record<string, { spend: number; impressions: number }> = {};
  filtered.forEach((r) => {
    if (!brandTotals[r.marca]) brandTotals[r.marca] = { spend: 0, impressions: 0 };
    brandTotals[r.marca].spend += r.spend;
    brandTotals[r.marca].impressions += r.impressions;
  });

  const top10 = Object.entries(brandTotals)
    .sort((a, b) => b[1].spend - a[1].spend)
    .slice(0, 10);

  const chartData = top10.map(([marca, vals], i) => ({
    marca: marca.length > 14 ? marca.slice(0, 14) + "…" : marca,
    Spend: vals.spend,
    impressions: vals.impressions,
    color: COLORS[i % COLORS.length],
  }));

  const totalSpend = top10.reduce((s, [, v]) => s + v.spend, 0);
  const totalImpressions = top10.reduce((s, [, v]) => s + v.impressions, 0);
  const availableTypes = mode === "online" ? ONLINE_TYPES : OFFLINE_TYPES;

  return (
    <div style={{ minHeight: "100vh", background: "#f9fafb", color: "#111827", fontFamily: FONT, padding: "40px 48px" }}>

      {/* Header */}
      <div style={{ marginBottom: "32px", display: "flex", justifyContent: "space-between", alignItems: "flex-end" }}>
        <div>
          <div style={{ fontSize: "10px", letterSpacing: "4px", color: "#9ca3af", marginBottom: "6px", textTransform: "uppercase" }}>Media Investment Report</div>
          <h1 style={{ fontSize: "26px", fontWeight: 600, margin: 0, color: "#111827" }}>Ad Spend Overview</h1>
          {lastUpdated && <div style={{ fontSize: "11px", color: "#9ca3af", marginTop: "4px" }}>Última actualización: {lastUpdated}</div>}
        </div>

        <div style={{ display: "flex", alignItems: "center", gap: "12px" }}>
          {/* Refresh */}
          <button onClick={fetchData} style={{
            padding: "8px 14px", background: "#fff", border: "1px solid #e5e7eb",
            borderRadius: "6px", fontFamily: FONT, fontSize: "11px", color: "#6b7280",
            cursor: "pointer",
          }}>↻ Actualizar</button>

          {/* Toggle */}
          <div style={{ display: "flex", background: "#e5e7eb", borderRadius: "8px", padding: "4px", gap: "4px" }}>
            {(["offline", "online"] as const).map((m) => (
              <button key={m} onClick={() => { setMode(m); setTypeFilter(null); }} style={{
                padding: "8px 20px", background: mode === m ? "#fff" : "transparent",
                color: mode === m ? "#111827" : "#6b7280", border: "none", borderRadius: "6px",
                fontFamily: FONT, fontSize: "11px", letterSpacing: "1px", textTransform: "uppercase",
                cursor: "pointer", fontWeight: mode === m ? 600 : 400,
                boxShadow: mode === m ? "0 1px 4px rgba(0,0,0,0.1)" : "none", transition: "all 0.2s",
              }}>{m}</button>
            ))}
          </div>
        </div>
      </div>

      {/* Loading */}
      {loading && (
        <div style={{ textAlign: "center", padding: "80px", color: "#9ca3af", fontSize: "13px" }}>
          Cargando datos desde GitHub...
        </div>
      )}

      {/* Error */}
      {error && !loading && (
        <div style={{ background: "#fef2f2", border: "1px solid #fecaca", borderRadius: "8px", padding: "20px", color: "#dc2626", fontSize: "13px", marginBottom: "24px" }}>
          {error} — <span style={{ cursor: "pointer", textDecoration: "underline" }} onClick={fetchData}>Reintentar</span>
        </div>
      )}

      {!loading && rows.length > 0 && (
        <>
          {/* Date range */}
          <div style={{ display: "flex", gap: "16px", alignItems: "center", marginBottom: "32px", flexWrap: "wrap" }}>
            {[{ label: "Desde", val: fromDate, set: setFromDate }, { label: "Hasta", val: toDate, set: setToDate }].map(({ label, val, set }) => (
              <div key={label} style={{ display: "flex", alignItems: "center", gap: "8px" }}>
                <label style={{ fontSize: "11px", color: "#6b7280" }}>{label}</label>
                <input type="date" value={val} onChange={(e) => set(e.target.value)} style={{
                  padding: "8px 12px", border: "1px solid #e5e7eb", borderRadius: "6px",
                  fontFamily: FONT, fontSize: "12px", color: "#374151", background: "#fff",
                }} />
              </div>
            ))}
          </div>

          {/* KPIs */}
          <div style={{ display: "grid", gridTemplateColumns: "1fr 1fr 1fr", gap: "16px", marginBottom: "32px" }}>
            {[
              { label: "Inversión Total", value: fmt(totalSpend) },
              mode === "online"
                ? { label: "Impresiones Totales", value: fmtImpressions(totalImpressions) }
                : { label: "Tipos de Medio", value: String(availableTypes.filter(t => filtered.some(r => r.tipo === t)).length) },
              { label: "Marcas (Top 10)", value: String(top10.length) },
            ].map((kpi, i) => (
              <div key={i} style={{ background: "#fff", padding: "24px 28px", borderRadius: "12px", border: "1px solid #e5e7eb", boxShadow: "0 1px 4px rgba(0,0,0,0.04)" }}>
                <div style={{ fontSize: "10px", letterSpacing: "2px", color: "#9ca3af", marginBottom: "10px", textTransform: "uppercase" }}>{kpi.label}</div>
                <div style={{ fontSize: "28px", fontWeight: 600, color: "#2563eb" }}>{kpi.value}</div>
              </div>
            ))}
          </div>

          {/* Type Filter Pills */}
          <div style={{ display: "flex", gap: "8px", marginBottom: "24px", flexWrap: "wrap" }}>
            <button onClick={() => setTypeFilter(null)} style={{
              padding: "6px 16px", background: !typeFilter ? "#111827" : "#fff",
              border: `1px solid ${!typeFilter ? "#111827" : "#e5e7eb"}`,
              color: !typeFilter ? "#fff" : "#6b7280", fontFamily: FONT,
              fontSize: "10px", cursor: "pointer", borderRadius: "20px", fontWeight: 500,
            }}>Todos</button>
            {availableTypes.map((t) => (
              <button key={t} onClick={() => setTypeFilter(typeFilter === t ? null : t)} style={{
                padding: "6px 16px",
                background: typeFilter === t ? "#2563eb" : "#fff",
                border: `1px solid ${typeFilter === t ? "#2563eb" : "#e5e7eb"}`,
                color: typeFilter === t ? "#fff" : "#6b7280",
                fontFamily: FONT, fontSize: "10px", cursor: "pointer", borderRadius: "20px", fontWeight: 500,
              }}>{t}</button>
            ))}
          </div>

          {/* Chart */}
          <div style={{ background: "#fff", border: "1px solid #e5e7eb", borderRadius: "12px", padding: "32px 24px 16px", boxShadow: "0 1px 4px rgba(0,0,0,0.04)" }}>
            <div style={{ fontSize: "10px", letterSpacing: "2px", color: "#9ca3af", marginBottom: "24px", textTransform: "uppercase" }}>
              Top 10 Marcas por Inversión
            </div>
            {chartData.length === 0 ? (
              <div style={{ textAlign: "center", padding: "60px", color: "#9ca3af", fontSize: "13px" }}>
                No hay datos para el período y filtros seleccionados
              </div>
            ) : (
              <ResponsiveContainer width="100%" height={360}>
                <BarChart data={chartData} barCategoryGap="25%">
                  <XAxis dataKey="marca" tick={{ fill: "#9ca3af", fontSize: 10, fontFamily: FONT }} axisLine={{ stroke: "#f3f4f6" }} tickLine={false} />
                  <YAxis tickFormatter={fmt} tick={{ fill: "#d1d5db", fontSize: 10, fontFamily: FONT }} axisLine={false} tickLine={false} width={65} />
                  <Tooltip content={<CustomTooltip />} cursor={{ fill: "#f9fafb" }} />
                  <Bar dataKey="Spend" radius={[4, 4, 0, 0]}>
                    {chartData.map((entry, i) => (
                      <Cell key={i} fill={entry.color} />
                    ))}
                  </Bar>
                </BarChart>
              </ResponsiveContainer>
            )}
          </div>

          {/* Legend */}
          <div style={{ marginTop: "20px", display: "flex", gap: "20px", flexWrap: "wrap" }}>
            {chartData.map((entry, i) => (
              <div key={i} style={{ display: "flex", alignItems: "center", gap: "8px" }}>
                <div style={{ width: "10px", height: "10px", background: entry.color, borderRadius: "2px" }} />
                <span style={{ fontSize: "11px", color: "#6b7280" }}>{entry.marca}</span>
              </div>
            ))}
          </div>
        </>
      )}
    </div>
  );
}
